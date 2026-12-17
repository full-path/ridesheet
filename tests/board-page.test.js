// Opens the trip board page in headless Chrome with a stand-in for the server.
// Skipped if Chrome isn't installed, except on GitHub, where it must run.
const test = require("node:test")
const assert = require("node:assert")
const fs = require("node:fs")
const os = require("node:os")
const path = require("node:path")
const {execFileSync} = require("node:child_process")
const {repoRoot} = require("./support/fake-spreadsheet")

const chrome = [
  process.env.CHROME_PATH,
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/usr/bin/google-chrome",
  "/usr/bin/chromium",
].find(file => file && fs.existsSync(file))
const skip = !chrome && !process.env.CI ? "Chrome isn't installed" : false

// Runs in the page before the board's own script. Looking up OCPT is view-only,
// TANK can act, and `serverError` makes every call fail.
function fakeServer() {
  window.calls = []
  window.serverError = null
  const trip = {
    id: "T1", customer: '<img src=x onerror="window.injected=1">', puTime: "9:00", doTime: "10:00",
    fields: {"Notes": 'two\nlines, and "quotes"', "Guests": "1"},
  }
  const board = agency => ({
    agency: agency || "", agencies: ["OCPT", "TANK"], canAct: agency === "TANK", userEmail: "x@y.org",
    accessErrors: agency ? [] : ['Entry "x:OCTP" is wrong.'], maxTextLength: 5, maxBulkTrips: 1,
    tripResults: ["Completed"], exportFields: ["Notes", "Guests"],
    settings: {agency: "", format: "tsv", fields: ["Notes", "Guests"], template: "", includeHeader: true},
    offered: agency ? [trip] : [], open: [], claimed: [],
  })
  const runner = () => {
    let onSuccess = () => {}, onFailure = () => {}
    const answer = (name, args, value) => {
      window.calls.push([name, ...args])
      window.serverError ? onFailure(new Error(window.serverError)) : onSuccess(value)
    }
    const api = {
      withSuccessHandler(fn) { onSuccess = fn; return api },
      withFailureHandler(fn) { onFailure = fn; return api },
      nkaddGetBoardData(agency) { answer("nkaddGetBoardData", [agency], board(agency)) },
    }
    for (const name of ["nkaddSaveUiSettings", "nkaddUiClaim", "nkaddUiDecline", "nkaddUiClaimMany"]) {
      api[name] = (...args) => answer(name, args, {ok: true, message: "done"})
    }
    return api
  }
  window.google = {script: {get run() { return runner() }}}
}

// Runs in the page after the board's own script, and returns what it saw.
function probe() {
  const $ = selector => document.querySelector(selector)
  const seen = {}
  const look = () => ({
    notice: !$("#notice").hidden, noticeText: $("#notice-message").textContent, agency: $("#agency").value,
    status: $("#signed-in").textContent, cards: document.querySelectorAll(".card").length,
    acceptButtons: document.querySelectorAll("[data-act=accept]").length,
    bulkButtons: $("#accept-selected").style.display !== "none",
    empty: ($(".empty strong") || {}).textContent || "",
  })
  const choose = agency => { $("#agency").value = agency; $("#agency").dispatchEvent(new Event("change")) }

  seen.blank = look()
  choose("OCPT"); seen.viewOnly = look()
  choose("TANK"); seen.canAct = look()
  seen.injected = !!window.injected || !!$(".card img")

  // A reason that is too long is asked for again, keeping the text.
  const answers = ["toolong", " fine "], prompts = []
  window.prompt = (question, text) => { prompts.push(text); return answers.length ? answers.shift() : null }
  $("[data-act=decline]").click()
  seen.prompts = prompts.slice()
  seen.declineCall = window.calls.at(-1)

  window.confirm = () => true
  seen.tooMany = [tooManySelected(["a"]), tooManySelected(["a", "b"])]

  const exported = format => { settings.format = format; return buildExportText(trips("offered")) }
  settings.template = "{Guests}/{Nope}/{toString}!"
  seen.exports = Object.fromEntries(["tsv", "csv", "labeled", "template"].map(format => [format, exported(format)]))

  const denied = "We're sorry, a server error occurred while reading from storage. Error code PERMISSION_DENIED."
  seen.mixup = [denied, "PERMISSION_DENIED", "Something else", null].map(message => isAccountMixup(message && new Error(message)))
  window.serverError = denied
  $("[data-act=accept]").click(); seen.deniedAction = look()
  $("#refresh").click(); seen.deniedLoad = look()

  // TANK's board was showing. Switch to OCPT, have that load fail, then use
  // every control. TANK's trips must not come back under OCPT's name.
  const errors = []
  window.onerror = message => { errors.push(String(message)) }
  const useEverything = () => {
    document.querySelectorAll(".tab").forEach(tab => tab.click())
    $(".tab[data-list=offered]").click()
    ;["#select-all", "#accept-selected", "#decline-selected", "#toggle-panel", "#toggle-panel", "#copy"].forEach(id => $(id).click())
    for (const id of ["#format", "#include-header", "#template", "#add-field"]) {
      if ($(id).disabled) continue   // a person can't change these
      $(id).dispatchEvent(new Event("input", {bubbles: true}))
      $(id).dispatchEvent(new Event("change", {bubbles: true}))
    }
  }
  choose("OCPT"); useEverything()
  seen.failedSwitch = {...look(), count: $("[data-count=offered]").textContent, preview: $("#preview").value}
  window.serverError = null
  $("#retry-load") ? $("#retry-load").click() : $("#refresh").click()
  seen.retried = {...look(), boardAgency: board && board.agency}

  // The same when nothing has ever loaded.
  board = null; settings = null; window.serverError = "boom"
  load(null); useEverything()
  seen.neverLoaded = look()
  window.serverError = null
  choose("TANK"); useEverything()
  seen.recovered = {...look(), formatDisabled: $("#format").disabled}
  seen.errors = errors
  return seen
}

let cached
function seenInChrome() {
  if (cached) return cached
  assert.ok(chrome, "Chrome isn't installed")
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "nkadd-board-"))
  try {
    const run = `
      let result
      try { result = (${probe})() } catch (e) { result = {error: String(e.stack)} }
      document.body.innerHTML = "<pre id=result></pre>"
      document.getElementById("result").textContent = encodeURIComponent(JSON.stringify(result))`
    // Functions as replacements, so a "$" in the code isn't treated as special.
    const html = fs.readFileSync(path.join(repoRoot, "nkadd_trip_board_local.html"), "utf8")
      .replace("<head>", () => `<head><script>(${fakeServer})()</script>`)
      .replace("</body>", () => `<script>${run}</script></body>`)
    const page = path.join(dir, "board.html")
    fs.writeFileSync(page, html)
    const dom = execFileSync(chrome, [
      "--headless", "--disable-gpu", "--no-first-run", ...(process.env.CI ? ["--no-sandbox"] : []),
      `--user-data-dir=${path.join(dir, "profile")}`, "--virtual-time-budget=2000", "--dump-dom", `file://${page}`,
    ], {encoding: "utf8", stdio: ["ignore", "pipe", "ignore"], timeout: 60000})
    cached = JSON.parse(decodeURIComponent(dom.match(/<pre id="result">([^<]*)<\/pre>/)[1]))
  } finally {
    fs.rmSync(dir, {recursive: true, force: true, maxRetries: 5, retryDelay: 200})
  }
  assert.strictEqual(cached.error, undefined)
  return cached
}

test("page: a lookup problem opens blank, with the problem in the banner", {skip}, () => {
  const {blank} = seenInChrome()
  assert.deepStrictEqual([blank.notice, blank.agency, blank.cards, blank.empty], [true, "", 0, "No agency selected"])
  assert.match(blank.noticeText, /Entry "x:OCTP" is wrong/)
})

test("page: another agency's board is view only; your own has the action buttons", {skip}, () => {
  const {viewOnly, canAct} = seenInChrome()
  assert.match(viewOnly.status, /View only/)
  assert.deepStrictEqual([viewOnly.cards, viewOnly.acceptButtons, viewOnly.bulkButtons], [1, 0, false])
  assert.doesNotMatch(canAct.status, /View only/)
  assert.deepStrictEqual([canAct.cards, canAct.acceptButtons, canAct.bulkButtons], [1, 1, true])
})

test("page: text from the spreadsheet is never treated as HTML", {skip}, () => {
  assert.strictEqual(seenInChrome().injected, false)
})

test("page: a long reason is asked for again with the text kept, then sent", {skip}, () => {
  const seen = seenInChrome()
  assert.deepStrictEqual(seen.prompts, ["", "toolong"])
  assert.deepStrictEqual(seen.declineCall, ["nkaddUiDecline", "T1", "TANK", " fine "])
  assert.deepStrictEqual(seen.tooMany, [false, true])
})

test("page: each copy format", {skip}, () => {
  assert.deepStrictEqual(seenInChrome().exports, {
    tsv: 'Notes\tGuests\ntwo lines, and "quotes"\t1',
    csv: 'Notes,Guests\n"two\nlines, and ""quotes""",1',
    labeled: 'Notes: two\nlines, and "quotes"\nGuests: 1',
    template: "1//!",
  })
})

test("page: the several-Google-accounts error is recognized and explained", {skip}, () => {
  const seen = seenInChrome()
  assert.deepStrictEqual(seen.mixup, [true, false, false, false])
  assert.match(seen.deniedAction.noticeText, /No trips were changed.*more than one Google account/)
  assert.match(seen.deniedLoad.empty, /which account/)
})

test("page: if switching agency fails, the old agency's trips don't come back", {skip}, () => {
  const {failedSwitch, retried} = seenInChrome()
  assert.deepStrictEqual([failedSwitch.agency, failedSwitch.cards, failedSwitch.count], ["OCPT", 0, "–"])
  assert.match(failedSwitch.empty, /which account/)
  assert.doesNotMatch(failedSwitch.preview, /quotes/)
  assert.deepStrictEqual([retried.agency, retried.boardAgency, retried.cards], ["OCPT", "OCPT", 1])
})

test("page: no control breaks while no board is loaded, and all work again after", {skip}, () => {
  const {neverLoaded, recovered, errors} = seenInChrome()
  assert.deepStrictEqual(errors, [])
  assert.strictEqual(neverLoaded.empty, "Couldn't load trips")
  assert.deepStrictEqual([recovered.cards, recovered.acceptButtons, recovered.formatDisabled], [1, 1, false])
})
