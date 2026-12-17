const test = require("node:test")
const assert = require("node:assert")
const {load, ids, rowOf, editCell} = require("./support/fake-spreadsheet")

test("input: unknown trip result, agency and bad trip IDs are refused", () => {
  const t = load()
  assert.match(t.run(`nkaddReportResults_("C1", "OCPT", {"Trip Result": "=1+1"})`).message, /Trip Results list/)
  assert.match(t.run(`nkaddClaimTrip_("T2", "Fake Agency")`).message, /Agencies list/)
  for (const id of ["null", "{}", "5", '""', '"x".repeat(101)']) assert.match(t.run(`nkaddClaimTrip_(${id}, "OCPT")`).message, /valid trip/)
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T1", "T2"], ["C1"]])
})

test("input: long or non-text reasons and notes are refused, 500 is accepted", () => {
  const t = load()
  assert.match(t.run(`nkaddDeclineTrip_("T1", "OCPT", "x".repeat(501))`).message, /501 characters/)
  assert.match(t.run(`nkaddClaimTrip_("T1", "OCPT", {a: 1})`).message, /valid text/)
  assert.strictEqual(rowOf(t.trips, "T1").Status, "Offered")
  assert.strictEqual(t.run(`nkaddDeclineTrip_("T1", "OCPT", "x".repeat(500))`).ok, true)
})

test("input: bulk lists are checked, capped and de-duplicated", () => {
  const t = load(), many = "Array.from({length: 51}, (_, i) => 'N' + i)"
  assert.match(t.run(`nkaddUiClaimMany(${many}, "OCPT")`).message, /too many/)
  assert.match(t.run(`nkaddUiClaimMany(["T1", 7], "OCPT")`).message, /isn't valid/)
  assert.match(t.run(`nkaddUiClaimMany("T1", "OCPT")`).message, /No trips/)
  assert.deepStrictEqual(ids(t.trips), ["T1", "T2"])
  assert.strictEqual(t.run(`nkaddUiClaimMany(["T1", "T1"], "OCPT")`).message, "1 trip claimed.")
})

test("formulas: new notes, and text already on the sheet, stay text", () => {
  const t = load(); t.trips.data[1][6] = "=IMPORTXML(1)"; t.trips.data[2][6] = "+1 859 555 0100"
  t.run(`nkaddClaimTrip_("T1", "OCPT", "=HYPERLINK(1)")`)
  const r = rowOf(t.claimed, "T1"); assert.deepStrictEqual([r.Notes, r["Agency Notes"]], ["=IMPORTXML(1)", "=HYPERLINK(1)"])
  t.run(`nkaddDeclineTrip_("T2", "OCPT", "full")`)
  assert.strictEqual(rowOf(t.trips, "T2").Notes, "+1 859 555 0100 | OCPT declined: full")
})

test("duplicates: same ID twice on a sheet, or already on the destination, is refused", () => {
  let t = load(); t.trips.data[2][0] = "T1"
  assert.match(t.run(`nkaddClaimTrip_("T1", "OCPT")`).message, /rows 2, 3/); assert.deepStrictEqual(ids(t.claimed), ["C1"])
  t = load(); t.claimed.data[1][0] = "T1"
  assert.match(t.run(`nkaddClaimTrip_("T1", "OCPT")`).message, /already on the Claimed Trips/)
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T1", "T2"], ["T1"]])
  editCell(t, "Trips", 2, "Status", "Claimed", "nkaddStatusEditTrigger")
  assert.ok(t.toasts.some(m => /already on the Claimed Trips/.test(m)))
})
