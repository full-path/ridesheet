const test = require("node:test")
const assert = require("node:assert")
const {load} = require("./support/fake-spreadsheet")

const t = load()
const call = (name, ...args) => {
  t.context.args = args
  return t.run(`${name}(...args)`)
}
const plain = value => JSON.parse(JSON.stringify(value))

test("Declined By: agencies are added once and matched by whole name", () => {
  assert.strictEqual(call("nkaddAddToDeclinedBy", "", "OCPT"), "OCPT")
  assert.strictEqual(call("nkaddAddToDeclinedBy", null, "OCPT"), "OCPT")
  assert.strictEqual(call("nkaddAddToDeclinedBy", "TANK ,, OCPT", "OCPT"), "TANK, OCPT")
  assert.strictEqual(call("nkaddAddToDeclinedBy", "TANK", ""), "TANK")
  assert.strictEqual(call("nkaddHasDeclined", "TANK, OCPT", "OCPT"), true)
  assert.strictEqual(call("nkaddHasDeclined", "TANK South", "TANK"), false)
  assert.strictEqual(call("nkaddHasDeclined", "", "TANK"), false)
})

test("plain text: only text that Sheets would read as a formula gets an apostrophe", () => {
  for (const value of ["=1+1", "+1 859", "-5", "@here", "  =1"]) assert.strictEqual(call("nkaddPlainText", value), "'" + value)
  for (const value of ["hello", "a=b", "", 5, -5, null]) assert.strictEqual(call("nkaddPlainText", value), value)
})

test("field values: the column name decides between a date, a time and both", () => {
  const when = new Date(2026, 0, 5, 14, 30)
  const format = name => call("nkaddFormatFieldValue", name, when, "America/New_York").split("@")[0]
  assert.strictEqual(format("Trip Date"), "M/d/yyyy")
  assert.strictEqual(format("PU Time"), "h:mm a")
  assert.strictEqual(format("Claim TS"), "M/d/yyyy h:mm a")
  assert.strictEqual(call("nkaddFormatFieldValue", "Guests", 0, ""), "0")
  assert.strictEqual(call("nkaddFormatFieldValue", "Notes", "", ""), "")
  assert.strictEqual(call("nkaddFormatFieldValue", "Notes", undefined, ""), "")
})

test("sort order: by date, then pickup time, with undated trips last", () => {
  const at = (day, hour) => ({"Trip Date": new Date(2026, 0, day), "PU Time": hour === null ? "" : new Date(1899, 11, 30, hour)})
  const rows = [{"Trip Date": ""}, at(6, 8), at(5, 15), at(5, 9), at(5, null)]
  const keys = rows.map(row => call("nkaddTripSortKey", row))
  assert.deepStrictEqual([...keys].sort((a, b) => a - b), [keys[4], keys[3], keys[2], keys[1], keys[0]])
})

test("addresses: notes in parentheses and plus codes are separated out", () => {
  const street = "412 N Main St, Williamstown, KY 41097, USA"
  assert.deepStrictEqual(plain(call("parseAddress", `${street} (side door)`)),
    {parenText: "side door", geocodeAddress: street, addressToFormat: street})
  assert.deepStrictEqual(plain(call("parseAddress", "849VCWC7+RW")),
    {geocodeAddress: "849VCWC7+RW", globalPlusCode: "849VCWC7+RW"})
  assert.deepStrictEqual(plain(call("parseAddress", `849VCWC7+RW; ${street}`)),
    {geocodeAddress: "849VCWC7+RW", globalPlusCode: "849VCWC7+RW", addressToFormat: street})
  assert.deepStrictEqual(plain(call("parseAddress", "CWC7+RW Mountain View, CA;")),
    {geocodeAddress: "CWC7+RW Mountain View, CA"})
  assert.strictEqual(call("extractCity", street), "Williamstown, KY")
})

test("map links: encoded, without the notes, and sensible when an address is missing", () => {
  const url = new URL(call("nkaddDirectionsUrl", "1 A St & B (gate 4)", "2 C St"))
  assert.strictEqual(url.searchParams.get("origin"), "1 A St & B")
  assert.strictEqual(url.searchParams.get("destination"), "2 C St")
  assert.strictEqual(new URL(call("nkaddDirectionsUrl", "", "2 C St")).searchParams.get("query"), "2 C St")
  assert.strictEqual(call("nkaddDirectionsUrl", "", ""), "")
  assert.strictEqual(call("nkaddPlaceUrl", "(note only)"), "")
  assert.strictEqual(new URL(call("createGoogleMapsDirectionsURL", "2 C St #5")).searchParams.get("destination"), "2 C St #5")
})
