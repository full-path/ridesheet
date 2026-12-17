// An in-memory stand-in for the spreadsheet and the Google services the NKADD
// code uses. load() runs the real .js files against it, in their own context.
//
// It imitates only what the code needs, and it imitates Sheets as we understand
// it. Anything that depends on how Sheets really behaves also belongs in
// nkadd_integration_tests_local.js, which runs inside the testing spreadsheet.

process.env.TZ = "America/New_York"

const vm = require("node:vm")
const fs = require("node:fs")
const path = require("node:path")

const repoRoot = path.join(__dirname, "..", "..")
const FORMULA = "FORMULA!"

// Like Sheets: a leading apostrophe marks plain text and isn't stored, and
// text starting with "=" or "+" becomes a formula.
function stored(value) {
  if (value === null) return ""
  if (typeof value === "string" && value[0] === "'") return value.slice(1)
  return typeof value === "string" && /^[=+]/.test(value) ? FORMULA : value
}

function makeRange(sheet, row, col, numRows, numCols) {
  const cell = (r, c) => {
    const value = (sheet.data[r - 1] || [])[c - 1]
    return value === undefined ? "" : value
  }
  const grid = read => Array.from({length: numRows}, (_, i) =>
    Array.from({length: numCols}, (_, j) => read(row + i, col + j)))
  const write = (r, c, value) => {
    while (sheet.data.length < r) sheet.data.push(Array(sheet.data[0].length).fill(""))
    sheet.data[r - 1][c - 1] = stored(value)
  }
  const range = {
    getSheet: () => sheet,
    getRow: () => row,
    getColumn: () => col,
    getWidth: () => numCols,
    getNumRows: () => numRows,
    getNumColumns: () => numCols,
    getLastRow: () => row + numRows - 1,
    getValue: () => cell(row, col),
    getValues: () => grid(cell),
    getDisplayValue: () => {
      const value = cell(row, col)
      const format = (sheet.rowFormats[row] || [])[col - 1]
      if (!(value instanceof Date) || format !== "M/d/yyyy h:mm am/pm") return String(value)
      return value.toLocaleString("en-US", {dateStyle: "short", timeStyle: "short"})
        .replace(/\/(\d\d),/, "/20$1").replace(/\s+(?=[AP]M)/, " ")
    },
    getDataValidation: () => sheet.copies.some(([, to, count]) => row >= to && row < to + count) ? {} : null,
    getFormula: () => cell(row, col) === FORMULA ? "=..." : "",
    getFormulas: () => grid((r, c) => r === 1 ? (sheet.headerFormulas[c - 1] || "") : ""),
    setValue: value => { write(row, col, value); return range },
    setValues: rows => {
      if (row > 1 && sheet.failAppend) throw new Error("simulated append failure")
      if (row + numRows - 1 > sheet.getMaxRows()) throw new Error("The coordinates of the range are outside the dimensions of the sheet.")
      sheet.writes++
      rows.forEach((values, i) => values.forEach((value, j) => write(row + i, col + j, value)))
      return range
    },
    setFontWeight: () => range,
    setNumberFormat: format => { sheet.numberFormats[col] = format; return range },
    // Kept by row, unlike setNumberFormat.
    getNumberFormats: () => grid((r, c) => (sheet.rowFormats[r] || [])[c - 1] || "General"),
    setNumberFormats: formats => { formats.forEach((values, i) => { sheet.rowFormats[row + i] = values.slice() }); return range },
    copyTo: (target, type) => {
      if (sheet.failFormat) throw new Error("simulated format failure")
      sheet.copies.push([row, target.getRow(), target.getNumRows(), type])
    },
    clearDataValidations: () => range,
  }
  return range
}

// Set failAppend, failDelete or failFormat on a sheet to simulate Google refusing a write.
function makeSheet(name, header, rows = [], {headerFormulas = []} = {}) {
  const sheet = {
    data: [header.slice(), ...rows.map(row => row.slice())],
    headerFormulas,
    numberFormats: {},
    rowFormats: {},
    copies: [],
    writes: 0,
    maxRows: rows.length + 1,
    failAppend: false,
    failDelete: false,   // or a number: how many deletes work first
    failFormat: false,
    getName: () => name,
    getSheetId: () => name,
    getLastRow() {
      let n = this.data.length
      while (n > 1 && this.data[n - 1].every(v => v === "" || v === null)) n--
      return n
    },
    getLastColumn() { return this.data[0].length },
    getMaxColumns() { return this.data[0].length },
    getMaxRows() { return Math.max(this.maxRows, this.data.length) },
    insertRowAfter() { this.insertRowsAfter(0, 1) },
    insertRowsAfter(row, count) { this.maxRows = this.getMaxRows() + count },
    deleteRow(row) { this.deleteRows(row, 1) },
    deleteRows(row, count) {
      if (this.failDelete === true || this.failDelete === 0) throw new Error("simulated delete failure")
      if (this.failDelete) this.failDelete--
      this.maxRows = this.getMaxRows() - count
      this.data.splice(row - 1, count)
    },
    deleteColumns(from, count) { this.data.forEach(row => row.splice(from - 1, count)) },
    getDataRange() { return makeRange(this, 1, 1, this.getLastRow(), this.getLastColumn()) },
    getRange(a, col, numRows = 1, numCols = 1) {
      if (typeof a !== "string") return makeRange(this, a, col, numRows, numCols)
      const wholeRow = a.match(/^A(\d+):(\d+)$/)
      if (!wholeRow) throw new Error(`The stand-in doesn't support getRange("${a}")`)
      return makeRange(this, Number(wholeRow[1]), 1, 1, this.getLastColumn())
    },
    setFrozenRows() {},
    protect() {
      const protection = {setDescription: () => protection, setWarningOnly: () => protection}
      return protection
    },
  }
  return sheet
}

const defaultAgencies = ["Proudworks", "OCPT", "TANK", "Scheben Care Center", "Meals on Wheels"]
const defaultUserAgencies = [
  " Dispatch@OCPT.org : OCPT", "boss@nkadd.org:All agencies", "dispatch@ocpt.org:Nonexistent Agency", "no-colon-entry", "",
]
const tripHeaders = ["Trip ID", "Trip Date", "Customer Name and ID", "Status", "Agency", "Declined By", "Notes", "Guests"]

/**
 * Starts a fresh spreadsheet: T1 is offered to OCPT, T2 is in the open pool,
 * and C1 is claimed by OCPT. The signed-in user is OCPT's dispatcher.
 *
 * In the result, `run(code)` evaluates code where the app's functions live, and
 * `control` changes how the stand-ins behave part way through a test.
 */
function load({
  email = "dispatch@ocpt.org",
  userAgencies = defaultUserAgencies,
  agencyList = defaultAgencies,   // null: no Agencies column at all
  noUserAgencyColumn = false,
  lockFree = true,
  skip = [],                      // app files to leave out, as a production push does
} = {}) {
  const toasts = []
  const errors = []
  const control = {failActivity: false, locksReleased: 0, events: []}

  const trips = makeSheet("Trips", tripHeaders, [
    ["T1", new Date(2026, 0, 5), "Ann (1)", "Offered", "OCPT", "", "", 0],
    ["T2", new Date(2026, 0, 6), "Bob (2)", "Needs Agency", "", "", "", 1],
  ])
  const claimed = makeSheet("Claimed Trips", [...tripHeaders, "Claim TS", "Agency Notes", "Trip Result"], [
    ["C1", new Date(2026, 0, 7), "Cy (3)", "Claimed", "OCPT", "", "", 2, new Date(), "", ""],
  ])
  const archive = makeSheet("Trip Archive", [...tripHeaders, "Trip Result", "Archive TS", "|Computed|"], [],
    {headerFormulas: {10: '={"|Computed|";…}'}})
  const sheets = {"Trips": trips, "Claimed Trips": claimed, "Trip Archive": archive}

  const column = values => {
    const rows = values.length ? values.map(value => [value]) : [[""]]
    return makeRange(makeSheet("Lookups", ["Values"], rows), 2, 1, rows.length, 1)
  }
  const namedRanges = {
    lookupAgencies: agencyList && column(agencyList),
    lookupTripResults: column(["Completed", "No-Show"]),
    lookupUserAgencies: noUserAgencyColumn ? null : column(userAgencies),
  }

  const spreadsheet = {
    getId: () => "ss",
    getName: () => "Fake spreadsheet",
    getSheetByName: name => sheets[name] || null,
    getNumSheets: () => Object.keys(sheets).length,
    getActiveSheet: () => trips,
    setActiveSheet() {},
    insertSheet(name) {
      if (control.failActivity) throw new Error("simulated activity failure")
      return sheets[name] = makeSheet(name, Array(26).fill(""))
    },
    getRangeByName: name => namedRanges[name] || null,
    getSpreadsheetTimeZone: () => "America/New_York",
    toast: (message, title) => toasts.push(`${title}: ${message}`),
    createDeveloperMetadataFinder() {
      const finder = {withLocationType: () => finder, withKey: () => finder, withValue: () => finder, find: () => []}
      return finder
    },
  }

  let uuids = 0
  const context = vm.createContext({
    // Shared so that dates and errors made here and in the app are the same types.
    Date, Error,
    console: {log() {}, error: message => errors.push(String(message))},
    SpreadsheetApp: {
      getActiveSpreadsheet: () => spreadsheet,
      getActive: () => spreadsheet,
      flush() { control.events.push("flush") },
      CopyPasteType: {PASTE_DATA_VALIDATION: "PASTE_DATA_VALIDATION"},
      DeveloperMetadataLocationType: {SHEET: "SHEET", COLUMN: "COLUMN"},
    },
    LockService: {
      getScriptLock: () => ({tryLock: () => lockFree, releaseLock() { control.locksReleased++; control.events.push("release") }}),
    },
    PropertiesService: {
      getDocumentProperties: () => ({getProperty: () => null, getProperties: () => ({})}),
      getUserProperties: () => ({getProperty: () => null, setProperty() {}}),
    },
    CacheService: {getScriptCache: () => ({get: () => null, put() {}})},
    Session: {
      getScriptTimeZone: () => "America/New_York",
      getActiveUser: () => ({getEmail: () => email}),
      getEffectiveUser: () => ({}),
    },
    Utilities: {
      getUuid: () => `uuid-${++uuids}`,
      formatDate: (date, timeZone, format) => `${format}@${date.toISOString()}`,
    },
    control,
  })
  fs.readdirSync(repoRoot)
    .filter(file => file.endsWith(".js") && !skip.includes(file))
    .forEach(file => vm.runInContext(fs.readFileSync(path.join(repoRoot, file), "utf8"), context, {filename: file}))
  const run = code => vm.runInContext(code, context)
  run(`
    getDocProp = name => name === "logLevel" ? "normal" : null
    getInBoundsRange = range => range
    applySheetFormatsAndValidation = () => {}
  `)

  return {
    run, context, control, spreadsheet, sheets, trips, claimed, archive, toasts, errors,
    activity: () => sheets["Trip Activity"],
  }
}

/** The Trip IDs on a sheet, in order. */
const ids = sheet => sheet.data.slice(1).map(row => row[0]).filter(Boolean)

/** One trip's row as an object keyed by column name. */
const rowOf = (sheet, id) => {
  const row = sheet.data.find(values => values[0] === id)
  return Object.fromEntries(sheet.data[0].map((name, i) => [name, row[i]]))
}

/** Types a value into a cell by hand and fires that column's edit trigger. */
const editCell = (app, sheetName, row, columnName, value, trigger) => {
  app.context.editedRange = app.sheets[sheetName].getRange(row, app.sheets[sheetName].data[0].indexOf(columnName) + 1)
  app.context.editedRange.setValue(value)
  app.run(`${trigger}(editedRange)`)
}

module.exports = {load, ids, rowOf, editCell, repoRoot}
