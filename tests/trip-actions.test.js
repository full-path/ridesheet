const test = require("node:test")
const assert = require("node:assert")
const {load, ids, rowOf, editCell} = require("./support/fake-spreadsheet")

test("claim an offered trip moves it, keeps 0, stamps Claim TS", () => {
  const t = load(); const res = t.run(`nkaddClaimTrip_("T1", "OCPT", "note")`)
  assert.deepStrictEqual([res.ok, ids(t.trips), ids(t.claimed)], [true, ["T2"], ["C1", "T1"]])
  const r = rowOf(t.claimed, "T1")
  assert.strictEqual(r.Guests, 0); assert.strictEqual(r.Status, "Claimed"); assert.ok(r["Claim TS"] instanceof Date)
  assert.strictEqual(r["Agency Notes"], "note"); assert.strictEqual(t.control.locksReleased, 1)
})

test("claim of a trip offered to another agency is refused", () => {
  const t = load(); const res = t.run(`nkaddClaimTrip_("T1", "Proudworks")`)
  assert.strictEqual(res.ok, false); assert.match(res.message, /no longer available/); assert.deepStrictEqual(ids(t.trips), ["T1", "T2"])
})

test("claim from the open pool works; after declining, it is refused", () => {
  const t = load()
  assert.strictEqual(t.run(`nkaddDeclineTrip_("T2", "OCPT", "no van")`).ok, true)
  assert.strictEqual(t.run(`nkaddClaimTrip_("T2", "OCPT")`).ok, false)
  assert.strictEqual(t.run(`nkaddClaimTrip_("T2", "Proudworks")`).ok, true)
})

test("append failure: reported as failure, nothing moves, error logged", () => {
  const t = load(); t.claimed.failAppend = true
  const res = t.run(`nkaddClaimTrip_("T1", "OCPT")`)
  assert.strictEqual(res.ok, false); assert.match(res.message, /Refresh/)
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T1", "T2"], ["C1"]])
  assert.ok(t.errors.some(e => /simulated append failure/.test(e)))
})

test("delete failure: appended row is rolled back, trip stays only on Trips", () => {
  const t = load(); t.trips.failDelete = true
  const res = t.run(`nkaddClaimTrip_("T1", "OCPT")`)
  assert.strictEqual(res.ok, false)
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T1", "T2"], ["C1"]])
})

test("busy lock: friendly message, nothing logged, nothing moved", () => {
  const t = load({lockFree: false}); const res = t.run(`nkaddClaimTrip_("T1", "OCPT")`)
  assert.strictEqual(res.ok, false); assert.match(res.message, /in progress/); assert.deepStrictEqual(t.errors, [])
  assert.deepStrictEqual(ids(t.trips), ["T1", "T2"])
})

test("formatting failure after a successful move still reports success", () => {
  const t = load(); t.control.failFormat = true
  assert.strictEqual(t.run(`nkaddClaimTrip_("T1", "OCPT")`).ok, true); assert.ok(t.errors.some(e => /format failure/.test(e)))
})

test("decline an offered trip: Declined, agency cleared, Declined By and Notes set", () => {
  const t = load(); assert.strictEqual(t.run(`nkaddDeclineTrip_("T1", "OCPT", "full")`).ok, true)
  const r = rowOf(t.trips, "T1")
  assert.deepStrictEqual([r.Status, r.Agency, r["Declined By"], r.Notes], ["Declined", "", "OCPT", "OCPT declined: full"])
})

test("report results: archived with result in one move; other agency refused; formula column left empty", () => {
  const t = load()
  assert.strictEqual(t.run(`nkaddReportResults_("C1", "Proudworks", {"Trip Result": "Completed"})`).ok, false)
  assert.strictEqual(t.run(`nkaddReportResults_("C1", "OCPT", {"Trip Result": "Completed"})`).ok, true)
  assert.deepStrictEqual([ids(t.claimed), ids(t.archive)], [[], ["C1"]])
  const r = rowOf(t.archive, "C1")
  assert.deepStrictEqual([r["Trip Result"], r.Status, r["|Computed|"], r.Guests], ["Completed", "Closed", "", 2])
})

test("report results: archive failure leaves the trip visible and unchanged on Claimed Trips", () => {
  const t = load(); t.archive.failAppend = true
  assert.strictEqual(t.run(`nkaddReportResults_("C1", "OCPT", {"Trip Result": "Completed"})`).ok, false)
  assert.strictEqual(rowOf(t.claimed, "C1")["Trip Result"], "")
})

test("return: back on Trips as Needs Agency, agency recorded in Declined By; other agency refused", () => {
  const t = load()
  assert.strictEqual(t.run(`nkaddReturnTrip_("C1", "Proudworks")`).ok, false)
  assert.strictEqual(t.run(`nkaddReturnTrip_("C1", "OCPT")`).ok, true)
  const r = rowOf(t.trips, "C1")
  assert.deepStrictEqual([r.Status, r.Agency, r["Declined By"]], ["Needs Agency", "", "OCPT"])
})

test("edit trigger: a failed move shows a toast instead of failing silently", () => {
  const t = load(); t.claimed.failAppend = true
  editCell(t, "Trips", 2, "Status", "Claimed", "nkaddStatusEditTrigger")
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T1", "T2"], ["C1"]])
  assert.ok(t.toasts.some(m => /Trip not moved/.test(m)), t.toasts.join("; "))
})

test("edit trigger: setting Status to Claimed moves the trip", () => {
  const t = load()
  editCell(t, "Trips", 2, "Status", "Claimed", "nkaddStatusEditTrigger")
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T2"], ["C1", "T1"]]); assert.ok(t.toasts.some(m => /Trip claimed/.test(m)))
})

test("bulk claim: one refused trip doesn't stop the rest", () => {
  const t = load(); const res = t.run(`nkaddRunForEach(["T1", "T2", "NOPE"], id => nkaddClaimTrip_(id, "OCPT"), "claimed")`)
  assert.strictEqual(res.ok, false); assert.match(res.message, /2 trips claimed; 1 trip could not be: NOPE/)
})
