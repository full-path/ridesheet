const test = require("node:test")
const assert = require("node:assert")
const {load, ids} = require("./support/fake-spreadsheet")

test("access: email match ignores case and spaces; a bad agency is reported", () => {
  const a = load().run(`nkaddGetUserAccess()`)
  assert.deepStrictEqual([...a.agencies], ["OCPT"]); assert.strictEqual(a.errors.length, 1); assert.match(a.errors[0], /Nonexistent Agency/)
})

test("access: staff get every agency", () => {
  const t = load({email: "boss@nkadd.org"}); const a = t.run(`nkaddGetUserAccess()`)
  assert.strictEqual(a.isStaff, true); assert.strictEqual(a.agencies.length, 5)
})

test("access: unlisted user, blank email and missing column each give an error", () => {
  assert.match(load({email: "stranger@x.org"}).run(`nkaddGetUserAccess()`).errors[0], /isn't linked to an agency/)
  assert.match(load({email: ""}).run(`nkaddGetUserAccess()`).errors[0], /which account/)
  assert.match(load({noUserAgencyColumn: true}).run(`nkaddGetUserAccess()`).errors[0], /no "User:Agency" column/)
})

test("board: clean entry opens on own agency, can view others but not act", () => {
  const t = load({userAgencies: ["dispatch@ocpt.org:OCPT"]})
  const own = t.run(`nkaddGetBoardData(null)`), other = t.run(`nkaddGetBoardData("Proudworks")`)
  assert.deepStrictEqual([own.agency, own.canAct, own.accessErrors.length, own.agencies.length, own.offered.length], ["OCPT", true, 0, 5, 1])
  assert.deepStrictEqual([other.agency, other.canAct, other.open.length], ["Proudworks", false, 1])
})

test("board: any lookup error opens blank with no trips; any agency can then be viewed", () => {
  const cases = [{}, {email: "stranger@x.org"}, {email: ""}, {noUserAgencyColumn: true}, {userAgencies: ["dispatch@ocpt.org:"]}]
  for (const c of cases) {
    const t = load(c), b = t.run(`nkaddGetBoardData(null)`)
    assert.deepStrictEqual([b.error, b.agency, b.canAct, b.offered.length + b.open.length + b.claimed.length], [undefined, "", false, 0])
    assert.ok(b.accessErrors.length)
    assert.deepStrictEqual(t.run(`nkaddGetBoardData("OCPT")`).offered.map(x => x.id).join(), "T1")
  }
  assert.strictEqual(load({email: "stranger@x.org"}).run(`nkaddUiClaim("T1", "OCPT", null)`).ok, false)
})

test("actions: acting for an agency you're not set up for is refused and changes nothing", () => {
  const t = load({email: "someone@proudworks.org", userAgencies: ["someone@proudworks.org:Proudworks"]})
  const res = t.run(`nkaddUiClaim("T1", "OCPT", null)`)
  assert.strictEqual(res.ok, false); assert.match(res.message, /aren't set up to act for OCPT/)
  assert.deepStrictEqual(ids(t.trips), ["T1", "T2"]); assert.strictEqual(res.done.length, 0)
  assert.strictEqual(t.run(`nkaddUiReturn("C1", "OCPT")`).ok, false)
  assert.strictEqual(t.run(`nkaddUiClaimMany(["T1", "T2"], "OCPT")`).ok, false)
  assert.deepStrictEqual(ids(t.trips), ["T1", "T2"])
})

test("actions: allowed agency works and returns only what changed", () => {
  const t = load(); const res = t.run(`nkaddUiClaim("T1", "OCPT", null)`)
  assert.strictEqual(res.ok, true, res.message); assert.deepStrictEqual([[...res.done], res.claimed.status, res.board], [["T1"], "Claimed", undefined])
  assert.deepStrictEqual(ids(t.claimed), ["C1", "T1"])
  assert.strictEqual(t.run(`nkaddUiReportResults("C1", "OCPT", "Completed")`).ok, true)
})

test("offer: non-staff are refused", () => {
  const t = load()
  t.run(`nkaddOfferSelectedTrips()`)
  assert.ok(t.toasts.some(m => /Only NKADD staff/.test(m)), t.toasts.join("; "))
})

test("agencies: empty or missing list never falls back to built-in names", () => {
  for (const agencyList of [[], null]) for (const email of ["dispatch@ocpt.org", "boss@nkadd.org"]) {
    const t = load({agencyList, email}), b = t.run(`nkaddGetBoardData("OCPT")`)
    assert.strictEqual(b.agencies.length, 0); assert.strictEqual(b.agency, ""); assert.strictEqual(b.canAct, false)
    assert.strictEqual(b.accessErrors.length, 1); assert.match(b.accessErrors[0], /Agencies list/)
    assert.strictEqual(b.offered.length + b.open.length + b.claimed.length, 0)
    const before = JSON.stringify([t.trips.data, t.claimed.data])
    assert.strictEqual(!!t.run(`nkaddUiClaim("T1", "OCPT", null)`).ok, false)
    assert.strictEqual(JSON.stringify([t.trips.data, t.claimed.data]), before)
  }
})

test("menu: demo and test items appear only where their files are installed; every item exists", () => {
  const extras = {nkaddLoadDemoTrips: "nkadd_demo_data_local.js", nkaddRunIntegrationTests: "nkadd_integration_tests_local.js",
    nkaddRunTimingReport: "nkadd_integration_tests_local.js"}
  for (const skip of [[], Object.values(extras)]) {
    const t = load({skip}), items = []
    let added = false
    const menu = {addItem: (label, fn) => { items.push(fn); return menu }, addSeparator: () => menu, addToUi() { added = true }}
    t.context.SpreadsheetApp.getUi = () => ({createMenu: () => menu})
    t.run(`buildLocalMenus()`)
    assert.ok(added)
    assert.strictEqual(items.length, skip.length ? 3 : 6)
    Object.keys(extras).forEach(fn => assert.strictEqual(items.includes(fn), !skip.length))
    items.forEach(fn => assert.strictEqual(t.run(`typeof ${fn}`), "function", fn))
  }
})

test("board: cards carry the appointment length in whole minutes, blank when there isn't one", () => {
  const t = load()
  const minutes = value => t.run(`nkaddBuildTripCards([{"Trip ID": "T1", "Est Appt Duration": ${value}}], [])[0].apptMinutes`)
  assert.deepStrictEqual(["45", "22.5", '""', "undefined", '"unknown"'].map(minutes), [45, 23, "", "", ""])
})

test("copy panel: the appointment length is copied in whole minutes", () => {
  const t = load()
  const copied = value => t.run(`nkaddBuildTripCards([{"Trip ID": "T1", "Est Appt Duration": ${value}}], ["Est Appt Duration"])[0].fields["Est Appt Duration"]`)
  assert.deepStrictEqual(["22.5", "44.4", "45", "0", '""'].map(copied), ["23", "44", "45", "0", ""])
})
