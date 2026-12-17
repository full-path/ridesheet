/**
 * @fileoverview Trip Activity: the record of who did what to each trip.
 *
 * Every offer, claim, decline, return, and reported result adds one row to the
 * Trip Activity sheet. The script only ever adds rows, so a trip that is
 * claimed, returned, and claimed again keeps its whole history.
 *
 * The user is whoever Google says is signed in when the action happens; it is
 * never taken from the browser. Two limits to know about:
 *
 * - Google often withholds the email from simple `onEdit` triggers, so changes
 *   typed straight into a sheet may be recorded as `nkaddUnknownEditor`.
 * - The sheet is not tamper-proof. The script runs as the person using it, so
 *   anyone whose actions it records must be able to edit the sheet. Manual
 *   edits only get a warning.
 *
 * The sheet's name, columns, and formats are configured in constants_local.js.
 */

/** @type {string} `"How"` value for actions taken on the partner-agency trip board. */
const nkaddViaBoard = "Trip board"

/** @type {string} `"How"` value for trips offered from the NKADD Coordination menu. */
const nkaddViaMenu = "Offer menu"

/** @type {string} `"How"` value for changes typed straight into a sheet. */
const nkaddViaSheet = "Edited in sheet"

/** @type {string} `"User"` value when Google doesn't say who edited a sheet. */
const nkaddUnknownEditor = "Unknown (edited in sheet)"

/**
 * Returns the signed-in user's email, or `""` when Google doesn't provide it.
 * @returns {string} The email in lower case.
 */
function nkaddGetActiveEmail() {
  try {
    return (Session.getActiveUser().getEmail() || "").trim().toLowerCase()
  } catch(e) {
    logError(e)
    return ""
  }
}

/**
 * Adds a row to Trip Activity for each trip. Call it after the trip has changed, while still
 * holding the script lock, so rows are in the order things happened. A failure
 * here is logged rather than thrown, because the trip has already changed.
 * @param {string} action - What happened, e.g. `"Claimed"`.
 * @param {string[]} tripIds - The trips it happened to. None means nothing to record.
 * @param {string} agency - The agency involved.
 * @param {string} how - One of `nkaddViaBoard`, `nkaddViaMenu`, `nkaddViaSheet`.
 * @param {string} [details] - Anything else worth keeping, e.g. a decline reason.
 */
function nkaddLogActivity_(action, tripIds, agency, how, details = "") {
  if (!tripIds.length) return
  nkaddTimeStep("Record activity", () => {
    try {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nkaddActivitySheetName) ||
        nkaddRestoreActivitySheet()
      const entry = {
        "When": new Date(),
        "Action": action,
        "Agency": agency,
        "User": nkaddGetActiveEmail() || (how === nkaddViaSheet ? nkaddUnknownEditor : "Unknown"),
        "How": how,
        "Details": details,
      }
      const headerNames = getSheetHeaderNames(sheet)
      const missing = ["Trip ID", ...Object.keys(entry)].filter(name => !headerNames.includes(name))
      if (missing.length) {
        console.error(`${nkaddActivitySheetName} is missing ${missing.join(", ")}. Entry: ${JSON.stringify({tripIds, ...entry})}`)
      }
      nkaddAppendRows(sheet, tripIds.map(tripId => {
        const values = {...entry, "Trip ID": tripId}
        return headerNames.map(name => nkaddPlainText(values[name] || null))
      }))
    } catch(e) {
      console.error(`Not recorded on ${nkaddActivitySheetName}: ${action}, trip ${tripIds.join(", ")}, ${agency}`)
      logError(e)
    }
  })
}

/**
 * Gets the Trip Activity sheet back when it isn't there under its own name. If
 * it was renamed, its name is restored from metadata, so the history isn't
 * split across two sheets; otherwise a new one is created.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} The sheet to record on.
 */
function nkaddRestoreActivitySheet() {
  fixSheetNames()
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nkaddActivitySheetName) || nkaddCreateActivitySheet()
}

/**
 * Creates the Trip Activity sheet from its configuration in `localColumns`
 * (constants_local.js). Setup does this, and so does the first action recorded
 * in a spreadsheet where setup hasn't been re-run. Only setup adds the metadata
 * that RideSheet's repair tools rely on.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} The new sheet.
 */
function nkaddCreateActivitySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const columns = getConfiguredColumns()[nkaddActivitySheetName]
  const columnNames = Object.keys(columns)
  const previousSheet = ss.getActiveSheet()
  const sheet = ss.insertSheet(nkaddActivitySheetName, ss.getNumSheets())
  if (sheet.getMaxColumns() > columnNames.length) {
    sheet.deleteColumns(columnNames.length + 1, sheet.getMaxColumns() - columnNames.length)
  }
  sheet.getRange(1, 1, 1, columnNames.length).setValues([columnNames]).setFontWeight("bold")
  sheet.setFrozenRows(1)
  columnNames.forEach((name, i) => {
    if (!columns[name].numberFormat) return
    sheet.getRange(2, i + 1, sheet.getMaxRows() - 1, 1).setNumberFormat(columns[name].numberFormat)
  })
  // insertSheet() switches to the new sheet; put the user back where they were.
  if (previousSheet) ss.setActiveSheet(previousSheet)
  try {
    sheet.protect()
      .setDescription("Filled in automatically. Editing it changes the record of who did what.")
      .setWarningOnly(true)
  } catch(e) { logError(e) }
  return sheet
}
