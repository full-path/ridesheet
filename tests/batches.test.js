const test = require("node:test")
const assert = require("node:assert")
const {load, ids, rowOf} = require("./support/fake-spreadsheet")

// Adds trips offered to OCPT after T1 and T2: B1, B2, …
function loadWith(count) {
  const t = load()
  for (let i = 1; i <= count; i++) {
    t.trips.data.push([`B${i}`, new Date(2026, 1, i), `Rider ${i}`, "Offered", "OCPT", "", `note ${i}`, i])
  }
  t.trips.maxRows = t.trips.data.length
  return t
}
const claim = (t, list) => t.run(`nkaddClaimTrips_(${JSON.stringify(list)}, "OCPT")`)

test("batch: rows that aren't together all move, and the ones between stay", () => {
  const t = loadWith(5)
  const result = claim(t, ["B4", "T1", "B2", "B3"])
  assert.deepStrictEqual([result.ok, result.message, [...result.done]], [true, "4 trips claimed.", ["B4", "T1", "B2", "B3"]])
  assert.deepStrictEqual(ids(t.trips), ["T2", "B1", "B5"])
  assert.deepStrictEqual(ids(t.claimed), ["C1", "B4", "T1", "B2", "B3"])
  for (const i of [2, 3, 4]) {
    const trip = rowOf(t.claimed, `B${i}`)
    assert.deepStrictEqual([trip["Customer Name and ID"], trip.Notes, trip.Guests, trip.Status], [`Rider ${i}`, `note ${i}`, i, "Claimed"])
  }
  assert.strictEqual(t.claimed.copies.length, 1)
})

test("batch: ten trips take one write to each sheet, the same as one", () => {
  const writes = list => {
    const t = loadWith(10)
    claim(t, list)
    assert.strictEqual(ids(t.claimed).length, list.length + 1)
    return [t.claimed.writes, t.activity().data.length - 1, t.control.locksReleased]
  }
  assert.deepStrictEqual(writes(["B1"]), [1, 1, 1])
  assert.deepStrictEqual(writes(Array.from({length: 10}, (_, i) => `B${i + 1}`)), [1, 10, 1])
})

test("batch: each refused trip is named, with the first reason", () => {
  const t = loadWith(2)
  t.trips.data.push([...t.trips.data.at(-1)])                // B2 twice
  t.claimed.data.push(["B1", ...t.claimed.data[1].slice(1)])  // B1 already claimed
  const result = claim(t, ["T1", "B1", "B2", "GONE"])
  assert.match(result.message, /^1 trip claimed; 3 trips could not be: B1, B2, GONE\. Trip B1 is already on/)
  assert.deepStrictEqual(ids(t.trips), ["T2", "B1", "B2", "B2"])
})

test("batch: if the write fails, nothing moves and nothing is recorded", () => {
  const t = loadWith(3)
  t.claimed.failAppend = true
  assert.match(claim(t, ["B1", "B2"]).message, /Something went wrong claiming those trips/)
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T1", "T2", "B1", "B2", "B3"], ["C1"]])
  assert.strictEqual(t.activity(), undefined)
})

test("batch: if deleting stops partway, no trip is lost or left on both sheets", () => {
  const t = loadWith(5)
  t.trips.failDelete = 1   // B5 goes, then B3 and B1 are refused
  const result = claim(t, ["B1", "B3", "B5"])
  assert.match(result.message, /^1 trip claimed; 2 trips could not be: B1, B3\./)
  assert.deepStrictEqual([[...result.done], result.failed.map(f => f.id).join()], [["B5"], "B1,B3"])
  assert.deepStrictEqual([ids(t.trips), ids(t.claimed)], [["T1", "T2", "B1", "B2", "B3", "B4"], ["C1", "B5"]])
  assert.deepStrictEqual(t.activity().data.slice(1).map(row => row[1]), ["B5"])
})

test("batch decline: every trip is updated and recorded with the reason", () => {
  const t = loadWith(2)
  const result = t.run(`nkaddDeclineTrips_(["B1", "T2", "B2"], "OCPT", "full")`)
  assert.deepStrictEqual([result.ok, result.message], [true, "3 trips declined."])
  const seen = ["B1", "T2", "B2"].map(id => rowOf(t.trips, id)).map(r => [r.Status, r.Agency, r["Declined By"], r.Notes])
  assert.deepStrictEqual(seen, [
    ["Declined", "", "OCPT", "note 1 | OCPT declined: full"],
    ["Needs Agency", "", "OCPT", "OCPT declined: full"],
    ["Declined", "", "OCPT", "note 2 | OCPT declined: full"],
  ])
  assert.strictEqual(t.activity().data.length, 4)
})

test("lock: changes are saved before the lock is released", () => {
  for (const action of [`nkaddDeclineTrip_("T1", "OCPT")`, `nkaddClaimTrip_("T1", "OCPT")`]) {
    const t = load()
    t.run(action)
    assert.deepStrictEqual(t.control.events.slice(-2), ["flush", "release"])
  }
})

test("browser: no function it can call changes a trip without checking the agency", () => {
  // google.script.run can call any top-level function without a trailing "_".
  // The signed-in user may act for Proudworks only; everything here is OCPT's.
  const options = {email: "a@proudworks.org", userAgencies: ["a@proudworks.org:Proudworks"]}
  const names = load(options).run(`Object.getOwnPropertyNames(globalThis).filter(name =>
    /^nkadd/.test(name) && !name.endsWith("_") && typeof globalThis[name] === "function").join()`).split(",")
  assert.ok(names.includes("nkaddUiClaim") && names.length > 30)
  const argLists = [["T1", "OCPT", "x"], [["T1"], "OCPT", "x"], ["C1", "OCPT", {"Trip Result": "Completed"}], [["C1"], "OCPT", "x"]]
  for (const name of names) {
    for (const args of argLists) {
      const t = load(options)
      const state = () => JSON.stringify([rowOf(t.trips, "T1"), rowOf(t.claimed, "C1"), ids(t.archive)])
      const before = state()
      try { t.run(`${name}(...${JSON.stringify(args)})`) } catch (e) { /* refusing by failing is fine */ }
      assert.strictEqual(state(), before, `${name}(${JSON.stringify(args)})`)
    }
  }
})
