// How the trip board behaves while changes are being saved in the background.
const test = require("node:test")
const assert = require("node:assert")
const {runInBoard, skip} = require("./support/board-page")

// Requests wait in `window.requests` until the probe answers them, so it decides
// what happens while one is on its way.
function heldServer() {
  window.requests = []
  window.sheet = {offered: ["A", "B", "C", "D"], open: ["P"], claimed: ["X"]}
  const trip = id => ({id, sortKey: id.charCodeAt(0), customer: `Rider ${id}`, status: "Offered", fields: {"Status": "Offered", "Notes": id}})
  window.boardNow = agency => ({
    agency, agencies: ["OCPT", "TANK"], canAct: true, userEmail: "", accessErrors: [], maxTextLength: 500, maxBulkTrips: 3,
    tripResults: ["Completed"], exportFields: ["Status", "Notes"],
    settings: {agency: "", format: "tsv", fields: ["Notes"], template: "", includeHeader: false},
    offered: window.sheet.offered.map(trip), open: window.sheet.open.map(trip), claimed: window.sheet.claimed.map(trip),
  })
  const runner = () => {
    const request = {}
    const api = {
      withSuccessHandler(fn) { request.succeed = fn; return api },
      withFailureHandler(fn) { request.fail = fn; return api },
      nkaddSaveUiSettings() {},
    }
    for (const name of ["nkaddGetBoardData", "nkaddUiClaim", "nkaddUiClaimMany", "nkaddUiDecline", "nkaddUiDeclineMany", "nkaddUiReturn", "nkaddUiReportResults"]) {
      api[name] = (...args) => { window.requests.push(Object.assign(request, {name, args})) }
    }
    return api
  }
  window.google = {script: {get run() { return runner() }}}
  window.claimed = {status: "Claimed", agency: "OCPT", fields: {"Status": "Claimed"}}
  window.confirm = () => true
  window.prompt = () => ""
}

// Puts helpers on `window` and loads the first board, then runs one scenario.
const scenario = body => new Function(`
  const $ = selector => document.querySelector(selector)
  const idsIn = list => board[list].map(trip => trip.id).join("")
  const lists = () => [idsIn("offered"), idsIn("open"), idsIn("claimed")].join("/")
  const card = id => $('.card[data-id="' + id + '"]')
  const click = (id, act) => card(id).querySelector("[data-act=" + act + "]").click()
  const sent = () => requests.map(r => [r.name, ...r.args])
  const next = () => requests.shift()
  const tab = name => $(".tab[data-list=" + name + "]").click()
  const ok = (ids, more) => ({ok: true, message: "ok", done: ids, failed: [], ...more})
  const runRefresh = () => { const id = Object.keys(timers).find(id => timers[id].ms === 1500); if (!id) return false; const t = timers[id]; delete timers[id]; t.fn(); return true }
  next().succeed(boardNow("OCPT"))
  return (${body})()
`)
const run = body => runInBoard(heldServer, {toString: () => scenario(body).toString()})

test("saving: the card is marked at once, and moves only when the server confirms", {skip}, () => {
  const seen = run(`() => {
    const seen = {}
    click("A", "accept")
    seen.marked = [card("A").textContent.includes("Accepting…"), !!card("A").querySelector("button"), document.body.classList.contains("busy"), $("#saving").textContent]
    seen.others = !!card("B").querySelector("[data-act=accept]")
    seen.before = lists()
    next().succeed(ok(["A"], {claimed}))
    seen.after = [lists(), $("#saving").textContent, $("[data-count=claimed]").textContent]
    tab("claimed")
    seen.card = [card("A").querySelector(".pill").textContent, board.claimed[0].fields.Status, board.claimed[0].fields.Notes]
    return seen
  }`)
  assert.deepStrictEqual(seen.marked, [true, false, false, "Saving 1 trip… keep this open"])
  assert.strictEqual(seen.others, true)
  assert.strictEqual(seen.before, "ABCD/P/X")
  assert.deepStrictEqual(seen.after, ["BCD/P/AX", "", "2"])
  assert.deepStrictEqual(seen.card, ["Claimed", "Claimed", "A"])
})

test("saving: one request at a time, and quick clicks are sent together up to the limit", {skip}, () => {
  const seen = run(`() => {
    const seen = {}
    ;["A", "B", "C", "D"].forEach(id => click(id, "accept"))
    tab("open"); click("P", "accept")
    seen.first = sent()
    next().succeed(ok(["A"], {claimed}))
    seen.second = sent()
    next().succeed(ok(["B", "C", "D"], {claimed}))
    seen.third = sent()
    next().succeed(ok(["P"], {claimed}))
    seen.end = [lists(), sent().length]
    return seen
  }`)
  assert.deepStrictEqual(seen.first, [["nkaddUiClaim", "A", "OCPT", null]])
  assert.deepStrictEqual(seen.second, [["nkaddUiClaimMany", ["B", "C", "D"], "OCPT"]])
  assert.deepStrictEqual(seen.third, [["nkaddUiClaim", "P", "OCPT", null]])
  assert.deepStrictEqual(seen.end, ["//ABCDPX", 0])
})

test("saving: declines with different reasons are never merged", {skip}, () => {
  const seen = run(`() => {
    const reasons = ["full", "full", "no van", "no van"]
    window.prompt = () => reasons.shift()
    ;["A", "B", "C", "D"].forEach(id => click(id, "decline"))
    const calls = []
    while (requests.length) { const r = next(); calls.push([r.name, ...r.args]); r.succeed(ok([].concat(r.args[0]))) }
    return {calls, lists: lists()}
  }`)
  assert.deepStrictEqual(seen.calls, [
    ["nkaddUiDecline", "A", "OCPT", "full"],
    ["nkaddUiDecline", "B", "OCPT", "full"],
    ["nkaddUiDeclineMany", ["C", "D"], "OCPT", "no van"],
  ])
  assert.strictEqual(seen.lists, "/P/X")
})

test("saving: a refused trip stays, with its rider and the reason in a lasting notice", {skip}, () => {
  const seen = run(`() => {
    $("#select-all").click(); click("D", "select")
    $("#accept-selected").click()
    next().succeed({ok: false, message: "summary", done: ["A", "C"], failed: [{id: "B", message: "Another agency has it."}], claimed})
    return {lists: lists(), notice: $("#notice-message").textContent, usable: !!card("B").querySelector("[data-act=accept]"), selected: Object.keys(selected).length}
  }`)
  assert.deepStrictEqual(seen, {lists: "BD/P/ACX", notice: "Rider B: Another agency has it.", usable: true, selected: 0})
})

test("saving: if the request fails, waiting changes are dropped and the board says so", {skip}, () => {
  const seen = run(`() => {
    click("A", "accept"); click("B", "accept"); click("C", "accept")
    next().fail(new Error("Network error"))
    return {notice: $("#notice-message").textContent, sent: sent().length, lists: lists(), saving: $("#saving").textContent,
      usable: document.querySelectorAll("[data-act=accept]").length, refreshes: runRefresh()}
  }`)
  assert.match(seen.notice, /Network error 2 more trips weren't sent\. Refresh/)
  assert.deepStrictEqual([seen.sent, seen.lists, seen.saving, seen.usable, seen.refreshes], [0, "ABCD/P/X", "", 4, true])
})

test("refresh: runs quietly once everything is saved, and not before", {skip}, () => {
  const seen = run(`() => {
    const seen = {}
    click("A", "accept"); click("B", "decline")
    next().succeed(ok(["A"], {claimed}))
    seen.early = runRefresh()
    next().succeed(ok(["B"]))
    seen.due = runRefresh()
    seen.call = sent()
    seen.blocked = document.body.classList.contains("busy")
    sheet = {offered: ["C", "D", "E"], open: [], claimed: ["A", "X"]}
    next().succeed(boardNow("OCPT"))
    seen.lists = lists()
    return seen
  }`)
  assert.deepStrictEqual(seen, {early: false, due: true, call: [["nkaddGetBoardData", "OCPT"]], blocked: false, lists: "CDE//AX"})
})

test("refresh: data read before a change was saved doesn't bring the trip back", {skip}, () => {
  const seen = run(`() => {
    $("#refresh").click()
    const load = next(), old = boardNow("OCPT")
    click("A", "accept"); tab("claimed"); card("X").querySelector("[data-act=return]").click()
    next().succeed(ok(["A"], {claimed}))
    next().succeed(ok(["X"]))
    load.succeed(old)
    const stale = lists()
    load.succeed(boardNow("OCPT"))
    return {stale}
  }`)
  assert.strictEqual(seen.stale, "BCD/P/A")
})

test("refresh: a trip read on both sheets, because it moved in between, shows once", {skip}, () => {
  const seen = run(`() => {
    click("A", "accept"); $("#refresh").click()
    const save = next(), load = next()
    save.succeed(ok(["A"], {claimed}))
    sheet.claimed = ["A", "X"]
    load.succeed(boardNow("OCPT"))
    return lists()
  }`)
  assert.strictEqual(seen, "BCD/P/AX")
})

test("refresh: a late answer for the agency you left is ignored", {skip}, () => {
  const seen = run(`() => {
    click("A", "accept"); next().succeed(ok(["A"], {claimed})); runRefresh()
    const quiet = next()
    $("#agency").value = "TANK"; $("#agency").dispatchEvent(new Event("change"))
    next().succeed(boardNow("TANK"))
    quiet.succeed(boardNow("OCPT"))
    return {agency: board.agency, picker: $("#agency").value}
  }`)
  assert.deepStrictEqual(seen, {agency: "TANK", picker: "TANK"})
})

test("switching agency while saving: the change still goes to the first agency", {skip}, () => {
  const seen = run(`() => {
    click("A", "accept"); click("B", "accept")
    const first = next()
    $("#agency").value = "TANK"; $("#agency").dispatchEvent(new Event("change"))
    next().succeed(boardNow("TANK"))
    first.succeed(ok(["A"], {claimed}))
    const second = sent()
    next().succeed(ok(["B"], {claimed}))
    return {second, lists: lists()}
  }`)
  assert.deepStrictEqual(seen.second, [["nkaddUiClaim", "B", "OCPT", null]])
  assert.strictEqual(seen.lists, "CD/P/X")
})

test("refresh: a half-made result choice survives, and a failed quiet refresh changes nothing", {skip}, () => {
  const seen = run(`() => {
    click("A", "accept"); tab("claimed")
    card("X").querySelector("select").value = "Completed"
    next().succeed(ok(["A"], {claimed}))
    const afterSave = card("X").querySelector("select").value
    runRefresh(); next().fail(new Error("offline"))
    return {afterSave, lists: lists(), notice: !$("#notice").hidden, choice: card("X").querySelector("select").value}
  }`)
  assert.deepStrictEqual(seen, {afterSave: "Completed", lists: "BCD/P/AX", notice: false, choice: "Completed"})
})

test("cards: the appointment length shows with or without an appointment time", {skip}, () => {
  const seen = run(`() => {
    Object.assign(board.offered[0], {apptTime: "10:00 AM", apptMinutes: 45})
    Object.assign(board.offered[1], {apptMinutes: 30})
    Object.assign(board.offered[2], {apptTime: "11:00 AM", apptMinutes: ""})
    renderList()
    return ["A", "B", "C", "D"].map(id => (card(id).textContent.match(/Appt [^)]*?(min\\)?|AM)(?! \\()/) || [""])[0])
  }`)
  assert.deepStrictEqual(seen, ["Appt 10:00 AM (about 45 min)", "Appt about 30 min", "Appt 11:00 AM", ""])
})
