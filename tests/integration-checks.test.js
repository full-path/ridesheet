// Runs the in-spreadsheet tests against the stand-in, so a mistake in them shows
// up here rather than in the testing spreadsheet.
const test = require("node:test")
const assert = require("node:assert")
const {load, ids} = require("./support/fake-spreadsheet")

const setupCheck = "Setup has been run: sheets, columns and repair metadata"
const runChecks = t => [...t.run(`nkaddIntegrationChecks_()`)]

test("integration checks: all pass except setup, which the stand-in doesn't imitate", () => {
  const t = load()
  const results = runChecks(t)
  assert.ok(results.length > 10)
  assert.deepStrictEqual(results.filter(r => !r.ok).map(r => r.name), [setupCheck],
    results.filter(r => !r.ok).map(r => `${r.name}: ${r.message}`).join("\n"))
})

test("integration checks: every test row is removed and no other row changes", () => {
  const t = load()
  t.run(`nkaddUiClaim("T1", "OCPT", null)`)
  const snapshot = () => JSON.stringify(Object.values(t.sheets).map(sheet => sheet.data.filter(row => row.some(v => v !== ""))))
  const before = snapshot()
  runChecks(t)
  assert.strictEqual(snapshot(), before)
})

test("integration checks: a broken move is reported, and still cleaned up", () => {
  const t = load()
  t.claimed.failAppend = true
  const failed = runChecks(t).filter(r => !r.ok).map(r => r.name)
  assert.ok(failed.some(name => name.startsWith("Claim:")), failed.join("; "))
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T1", "T2"], ["C1"]])
})

test("integration checks: text turning into a formula is caught", () => {
  const t = load()
  t.run(`nkaddPlainText = value => value`)
  const claim = runChecks(t).find(r => r.name.startsWith("Claim:"))
  assert.match(claim.message, /became a formula/)
})
