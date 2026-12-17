const test = require("node:test")
const assert = require("node:assert")
const {load, rowOf, editCell} = require("./support/fake-spreadsheet")

// Trip Activity rows as text, without the time.
const acts = t => t.activity() ? t.activity().data.slice(1).map(row => row.slice(1).join("|")) : []

test("activity: each board action adds one row with the signed-in user", () => {
  const t = load()
  t.run(`nkaddUiClaim("T1", "OCPT", "van 3")`); t.run(`nkaddUiReturn("T1", "OCPT")`)
  t.run(`nkaddUiDecline("T2", "OCPT", "=no van")`); t.run(`nkaddUiReportResults("C1", "OCPT", "Completed")`)
  const u = "|OCPT|dispatch@ocpt.org|Trip board|"
  assert.deepStrictEqual(acts(t), ["T1|Claimed" + u + "van 3", "T1|Returned" + u, "T2|Declined" + u + "=no van", "C1|Results reported" + u + "Completed"])
  assert.strictEqual(Object.prototype.toString.call(t.activity().data[1][0]), "[object Date]"); assert.deepStrictEqual(t.errors, [])
})

test("activity: refused and failed actions add nothing; bulk adds one row per trip", () => {
  let t = load(); t.run(`nkaddUiClaim("T1", "Proudworks", null)`); t.claimed.failAppend = true; t.run(`nkaddUiClaim("T1", "OCPT", null)`)
  assert.deepStrictEqual(acts(t), [])
  t = load(); t.run(`nkaddUiClaimMany(["T1", "T2", "NOPE"], "OCPT")`); assert.strictEqual(acts(t).length, 2)
})

test("activity: if recording fails, the trip still moves and the error is logged", () => {
  const t = load(); t.control.failActivity = true
  assert.strictEqual(t.run(`nkaddUiClaim("T1", "OCPT", null)`).ok, true)
  assert.ok(t.errors.some(e => /Not recorded.*Claimed, trip T1, OCPT/.test(e)))
})

test("activity: sheet edits are recorded, with or without an email", () => {
  for (const [email, who] of [["", "Unknown (edited in sheet)"], ["boss@nkadd.org", "boss@nkadd.org"]]) {
    const t = load({email})
    editCell(t, "Trips", 2, "Status", "Offered", "nkaddStatusEditTrigger")
    editCell(t, "Trips", 2, "Status", "Claimed", "nkaddStatusEditTrigger")
    editCell(t, "Claimed Trips", 2, "Trip Result", "No-Show", "nkaddTripResultEditTrigger")
    editCell(t, "Claimed Trips", 2, "Status", "Returned", "nkaddStatusEditTrigger")
    const e = `|OCPT|${who}|Edited in sheet|`
    assert.deepStrictEqual(acts(t), ["T1|Offered" + e, "T1|Claimed" + e, "C1|Results reported" + e + "No-Show", "T1|Returned" + e])
  }
})

test("activity: offering from the menu records each trip", () => {
  const t = load({email: "boss@nkadd.org"})
  t.run(`safeGetUi = () => ({prompt: () => ({getSelectedButton: () => 1, getResponseText: () => "tank"}), ButtonSet: {}, Button: {OK: 1}})
    getFullRows = r => r`)
  t.trips.getActiveRange = () => t.trips.getRange(2, 1, 2, t.trips.getLastColumn())
  t.run(`nkaddOfferSelectedTrips()`)
  assert.deepStrictEqual(acts(t), ["T1", "T2"].map(id => id + "|Offered|TANK|boss@nkadd.org|Offer menu|"), t.errors.join())
  assert.strictEqual(rowOf(t.trips, "T2").Status, "Offered")
})

test("activity: configured in constants_local like any other sheet", () => {
  const t = load(), want = "When,Trip ID,Action,Agency,User,How,Details"
  assert.strictEqual(t.run(`Object.keys(getConfiguredColumns()["Trip Activity"]).join()`), want)
  assert.ok(t.run(`getConfiguredSheets().includes("Trip Activity") && getConfiguredSheetsWithHeaders().includes("Trip Activity")`))
  t.run(`nkaddUiClaim("T1", "OCPT", null)`)
  assert.strictEqual(t.activity().data[0].join(), want); assert.strictEqual(t.activity().numberFormats[1], "M/d/yyyy h:mm am/pm")
})

test("activity: a renamed sheet is restored, not duplicated", () => {
  const t = load(); t.run(`nkaddUiClaim("T1", "OCPT", null)`)
  const old = t.activity(), real = t.spreadsheet.getSheetByName; let renamed = true, created = 0
  t.spreadsheet.getSheetByName = n => n === "Trip Activity" && renamed ? null : real(n)
  t.spreadsheet.insertSheet = () => { created++ }
  t.context.restore = () => { renamed = false }; t.run(`fixSheetNames = () => restore()`)
  t.run(`nkaddUiReturn("T1", "OCPT")`)
  assert.strictEqual(created, 0); assert.strictEqual(old.data.length, 3)
})
