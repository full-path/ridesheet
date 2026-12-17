// Opens the trip board page in headless Chrome with a stand-in for the server.
const assert = require("node:assert")
const fs = require("node:fs")
const os = require("node:os")
const path = require("node:path")
const {execFileSync} = require("node:child_process")
const {repoRoot} = require("./fake-spreadsheet")

const chrome = [
  process.env.CHROME_PATH,
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/usr/bin/google-chrome",
  "/usr/bin/chromium",
].find(file => file && fs.existsSync(file))

/** Page tests are skipped if Chrome isn't installed, except on GitHub, where they must run. */
const skip = !chrome && !process.env.CI ? "Chrome isn't installed" : false

/**
 * Runs `fakeServer` before the board's own script and `probe` after it, both
 * inside the page, and returns what `probe` returned. They can't use anything
 * from the test file. Timers never fire by themselves: each is kept in
 * `window.timers` as {fn, ms} for the probe to run.
 */
function runInBoard(fakeServer, probe) {
  assert.ok(chrome, "Chrome isn't installed")
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "nkadd-board-"))
  let seen
  try {
    const holdTimers = () => {
      window.timers = {}
      let last = 0
      window.setTimeout = (fn, ms) => { window.timers[++last] = {fn, ms}; return last }
      window.clearTimeout = id => { delete window.timers[id] }
    }
    const run = `
      let result
      try { result = (${probe})() } catch (e) { result = {error: String(e.stack)} }
      document.body.innerHTML = "<pre id=result></pre>"
      document.getElementById("result").textContent = encodeURIComponent(JSON.stringify(result))`
    // Functions as replacements, so a "$" in the code isn't treated as special.
    const html = fs.readFileSync(path.join(repoRoot, "nkadd_trip_board_local.html"), "utf8")
      .replace("<head>", () => `<head><script>(${holdTimers})();(${fakeServer})()</script>`)
      .replace("</body>", () => `<script>${run}</script></body>`)
    const page = path.join(dir, "board.html")
    fs.writeFileSync(page, html)
    const dom = execFileSync(chrome, [
      "--headless", "--disable-gpu", "--no-first-run", ...(process.env.CI ? ["--no-sandbox"] : []),
      `--user-data-dir=${path.join(dir, "profile")}`, "--virtual-time-budget=2000", "--dump-dom", `file://${page}`,
    ], {encoding: "utf8", stdio: ["ignore", "pipe", "ignore"], timeout: 60000})
    seen = JSON.parse(decodeURIComponent(dom.match(/<pre id="result">([^<]*)<\/pre>/)[1]))
  } finally {
    fs.rmSync(dir, {recursive: true, force: true, maxRetries: 5, retryDelay: 200})
  }
  assert.strictEqual(seen.error, undefined)
  return seen
}

module.exports = {runInBoard, skip}
