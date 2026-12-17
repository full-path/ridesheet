const test = require("node:test")
const assert = require("node:assert")
const {load, ids} = require("./support/fake-spreadsheet")

// An app whose clock moves only when a test says so, with the log captured.
function timedApp(options) {
  const t = load(options)
  t.logs = []
  t.context.console.log = message => t.logs.push(message)
  t.run(`let clock = 0; Date = class extends Date { static now() { return clock } }; const pass = ms => { clock += ms }`)
  return t
}

test("timing: steps and the remainder add up to the total, and repeats are summed", () => {
  const t = timedApp()
  const result = t.run(`nkaddTimeAction("Demo", () => {
    nkaddTimeStep("a", () => pass(100)); nkaddTimeStep("b", () => pass(30)); nkaddTimeStep("a", () => pass(50)); pass(20)
    return "done"
  })`)
  assert.strictEqual(result, "done")
  assert.deepStrictEqual(t.logs, ["[timing] Demo: 200 ms = a 150 + b 30 + other 20"])
})

test("timing: an error still gets out, is timed, and doesn't affect the next action", () => {
  const t = timedApp()
  assert.throws(() => t.run(`nkaddTimeAction("Bad", () => nkaddTimeStep("a", () => { pass(5); throw new Error("boom") }))`), /boom/)
  assert.match(t.logs[0], /Bad: 5 ms = a 5/)
  t.run(`nkaddTimeAction("Good", () => {})`)
  assert.strictEqual(t.logs[1], "[timing] Good: 0 ms = other 0")
})

test("timing: each click logs one line, with no trip or user details", () => {
  const t = timedApp()
  t.run(`nkaddGetBoardData("OCPT")`)
  t.run(`nkaddUiClaim("T1", "OCPT", "secret note")`)
  t.run(`nkaddUiClaimMany(["T2"], "OCPT")`)
  const lines = t.logs.filter(line => line.startsWith("[timing]"))
  assert.deepStrictEqual(lines.map(line => line.match(/\] (.*?):/)[1]), ["Load board", "Accept trip", "Accept selected"])
  for (const step of ["Check access", "Wait for lock", "Find trips", "Add rows", "Delete old rows", "Format new rows", "Record activity", "Save changes"]) {
    assert.ok(lines[1].includes(step), step)
  }
  assert.ok(!lines[1].includes("Read Trips"), "an action shouldn't reload the board")
  assert.doesNotMatch(lines.join(), /T1|T2|OCPT|ocpt|Ann|secret/)
})

test("timing report: covers every action and leaves no test rows behind", () => {
  const t = load()
  const before = JSON.stringify([t.trips.data, t.claimed.data, t.archive.data])
  const report = t.run(`nkaddTimingReport_()`)
  assert.match(report, /^Rows: Trips 2, Claimed Trips 1, Trip Archive 0/)
  assert.doesNotMatch(report, /failed|not timed/)
  for (const name of ["Load board", "Accept one", "Decline one", "Report one", "Accept 10", "Accept 25"]) assert.ok(report.includes(name), report)
  assert.strictEqual(JSON.stringify([t.trips.data, t.claimed.data, t.archive.data].map(d => d.filter(r => r.some(v => v !== "")))), before)
})

test("timing report: stops starting new timings when time is short, and says so", () => {
  const t = timedApp()
  t.run(`{ const add = nkaddAddTestTrips_; nkaddAddTestTrips_ = (...args) => { pass(150000); return add(...args) } }`)
  assert.match(t.run(`nkaddTimingReport_()`), /Accept 25 selected: not timed/)
  assert.deepStrictEqual(ids(t.trips), ["T1", "T2"])
})
