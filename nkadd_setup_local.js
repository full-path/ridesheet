/**
 * @fileoverview One-time setup for the NKADD coordination workflow.
 *
 * The core RideSheet build routines (`repairSheets()`, `rebuildAllMetadata()`)
 * repair sheets that already exist — they do not create missing sheets or
 * columns. `nkaddSetUpCoordination()` fills that gap for the coordination workflow by:
 *
 * 1. Adding the `"Trip Statuses"`, `"Agencies"`, and `"User:Agency"` lookup
 *    columns. The first two are seeded from `nkaddTripStatuses` /
 *    `nkaddAgencies` (constants_local.js); User:Agency is seeded with the
 *    person running setup as NKADD staff, and protected.
 * 2. Adding the columns `localColumns` (constants_local.js) lists for Trips and
 *    Trip Archive, such as `"Status"` and `"Est Appt Duration"`.
 * 3. Creating the `"Claimed Trips"` sheet with the header row defined in
 *    `localColumns` (constants_local.js), and the `"Trip Activity"` sheet that
 *    records who did what (nkadd_activity_local.js).
 * 4. Rebuilding named ranges, developer metadata, and validation so the new
 *    columns behave like every other configured column.
 *
 * The function is idempotent: it only adds what is missing and never
 * overwrites existing header cells or lookup values. It is safe to re-run
 * after editing the column configuration.
 *
 * New columns are appended to the right end of each sheet's header row. Once
 * created they can be dragged anywhere — Google Sheets moves the named ranges
 * and developer metadata along with the column, so the workflow keeps working.
 */

/**
 * Creates and repairs everything the NKADD coordination workflow needs.
 * Exposed on the "NKADD Coordination" menu (see `build_local.js`).
 */
function nkaddSetUpCoordination() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const ui = safeGetUi()
    let changes = []

    // 1. Lookup columns and their seed values.
    const lookupsSheet = ss.getSheetByName("Lookups")
    if (!lookupsSheet) {
      if (ui) ui.alert("The Lookups sheet is missing. Run RideSheet's normal setup first.")
      return
    }
    changes = changes.concat(nkaddAddMissingColumns(lookupsSheet, ["Trip Statuses", "Agencies", nkaddUserAgencyHeaderName]))
    changes = changes.concat(nkaddSeedLookupColumn(lookupsSheet, "Trip Statuses", nkaddTripStatuses))
    changes = changes.concat(nkaddSeedLookupColumn(lookupsSheet, "Agencies", nkaddAgencies))
    changes = changes.concat(nkaddSetUpUserAgencyColumn(lookupsSheet))

    // 2. Coordination columns on the sheets that already exist.
    changes = changes.concat(nkaddAddMissingColumns(ss.getSheetByName("Trips"), Object.keys(localColumns["Trips"])))
    changes = changes.concat(nkaddAddMissingColumns(ss.getSheetByName("Trip Archive"), Object.keys(localColumns["Trip Archive"])))

    // 3. The Claimed Trips and Trip Activity sheets.
    changes = changes.concat(nkaddCreateClaimedSheet())
    const activitySheet = ss.getSheetByName(nkaddActivitySheetName)
    if (activitySheet) {
      changes = changes.concat(
        nkaddAddMissingColumns(activitySheet, Object.keys(getConfiguredColumns()[nkaddActivitySheetName]))
      )
    } else {
      nkaddRestoreActivitySheet()
      changes.push(`Created or restored the "${nkaddActivitySheetName}" sheet.`)
    }

    // 4. Make the new columns behave like configured columns.
    buildNamedRanges()
    rebuildAllMetadata()
    repairSheets()

    const summary = changes.length
      ? changes.join("\n")
      : "Everything was already in place."
    log("NKADD coordination setup", summary)
    if (ui) {
      ui.alert("NKADD Coordination Setup", `Setup complete.\n\n${summary}`, ui.ButtonSet.OK)
    }
  } catch(e) { logError(e) }
}

/**
 * Appends any of `columnNames` that are not already present to the right end of
 * the sheet's header row.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The sheet to extend.
 * @param {string[]} columnNames - Header names that should exist on the sheet.
 * @returns {string[]} Human-readable descriptions of the columns that were added.
 */
function nkaddAddMissingColumns(sheet, columnNames) {
  if (!sheet) return []
  const changes = []
  columnNames.forEach(columnName => {
    // Re-read the headers each pass so the position accounts for columns added
    // earlier in this loop.
    const headerNames = getSheetHeaderNames(sheet, {forceRefresh: true})
    if (headerNames.includes(columnName)) return
    // `getSheetHeaderNames()` spans every column in the sheet and reports blank
    // headers as " ", so reuse the first empty column before widening the sheet.
    const blankPosition = headerNames.findIndex(headerName => !headerName.toString().trim()) + 1
    const newPosition = blankPosition || headerNames.length + 1
    if (sheet.getMaxColumns() < newPosition) {
      sheet.insertColumnAfter(sheet.getMaxColumns())
    }
    sheet.getRange(1, newPosition).setValue(columnName)
    changes.push(`Added column "${columnName}" to ${sheet.getName()}.`)
  })
  if (changes.length) getSheetHeaderNames(sheet, {forceRefresh: true})
  return changes
}

/**
 * Writes `values` into a Lookups column, but only when that column has no data
 * yet, so hand-edited lookup lists are never clobbered.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} lookupsSheet - The Lookups sheet.
 * @param {string} columnName - The lookup column header name.
 * @param {string[]} values - The values to seed the column with.
 * @returns {string[]} Human-readable descriptions of what was written.
 */
function nkaddSeedLookupColumn(lookupsSheet, columnName, values) {
  const headerNames = getSheetHeaderNames(lookupsSheet, {forceRefresh: true})
  const columnPosition = headerNames.indexOf(columnName) + 1
  if (!columnPosition) return []
  const lastRow = lookupsSheet.getMaxRows()
  const existing = lastRow > 1
    ? lookupsSheet.getRange(2, columnPosition, lastRow - 1, 1).getValues().flat().filter(value => !isBlankCell(value))
    : []
  if (existing.length) return []
  if (lookupsSheet.getMaxRows() < values.length + 1) {
    lookupsSheet.insertRowsAfter(lookupsSheet.getMaxRows(), values.length + 1 - lookupsSheet.getMaxRows())
  }
  lookupsSheet.getRange(2, columnPosition, values.length, 1).setValues(values.map(value => [value]))
  return [`Seeded ${pluralize(values.length, "value")} into Lookups!${columnName}.`]
}

/**
 * Creates the Claimed Trips sheet if it does not exist, using the column order
 * declared for it in `localColumns` (constants_local.js). If the sheet already
 * exists, any configured columns it is missing are appended instead.
 * @returns {string[]} Human-readable descriptions of what was created.
 */
function nkaddCreateClaimedSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const configuredColumns = Object.keys(getConfiguredColumns()[nkaddClaimedSheetName] || {})
  if (!configuredColumns.length) {
    logError(new Error(`No column configuration found for "${nkaddClaimedSheetName}".`))
    return []
  }
  let sheet = ss.getSheetByName(nkaddClaimedSheetName)
  if (sheet) {
    return nkaddAddMissingColumns(sheet, configuredColumns)
  }
  // Place the new sheet immediately after Trips so the two read as a pair.
  const tripsSheet = ss.getSheetByName("Trips")
  const insertIndex = tripsSheet ? tripsSheet.getIndex() : ss.getNumSheets()
  sheet = ss.insertSheet(nkaddClaimedSheetName, insertIndex)
  if (sheet.getMaxColumns() < configuredColumns.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), configuredColumns.length - sheet.getMaxColumns())
  } else if (sheet.getMaxColumns() > configuredColumns.length) {
    sheet.deleteColumns(configuredColumns.length + 1, sheet.getMaxColumns() - configuredColumns.length)
  }
  sheet.getRange(1, 1, 1, configuredColumns.length).setValues([configuredColumns]).setFontWeight("bold")
  sheet.setFrozenRows(1)
  return [`Created the "${nkaddClaimedSheetName}" sheet with ${pluralize(configuredColumns.length, "column")}.`]
}

/**
 * Seeds the User:Agency lookup column with the person running setup as
 * `email:All agencies`, so they aren't locked out of the trip board, and
 * protects the column so only they and the spreadsheet owner can edit it. It
 * decides who may act for which agency, while the rest of Lookups stays
 * editable. Protection is not a hard boundary, though: anyone with edit access
 * to the spreadsheet can also open its Apps Script project.
 *
 * Existing entries and an existing protection are left alone.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} lookupsSheet - The Lookups sheet.
 * @returns {string[]} Human-readable descriptions of what was changed.
 */
function nkaddSetUpUserAgencyColumn(lookupsSheet) {
  const columnPosition = getSheetHeaderNames(lookupsSheet, {forceRefresh: true}).indexOf(nkaddUserAgencyHeaderName) + 1
  if (!columnPosition) return []
  let changes = []
  const email = Session.getActiveUser().getEmail()
  if (email) {
    changes = changes.concat(
      nkaddSeedLookupColumn(lookupsSheet, nkaddUserAgencyHeaderName, [`${email}:${nkaddAllAgenciesValue}`])
    )
  }

  const description = "Who may act for which agency on the trip board"
  const alreadyProtected = lookupsSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)
    .some(protection => protection.getDescription() === description)
  if (!alreadyProtected) {
    // A whole-column range ("C:C"), so rows added later are covered too.
    const columnLetter = lookupsSheet.getRange(1, columnPosition).getA1Notation().replace(/\d+/, "")
    const protection = lookupsSheet.getRange(`${columnLetter}:${columnLetter}`)
      .protect().setDescription(description)
    protection.addEditor(Session.getEffectiveUser())
    protection.removeEditors(protection.getEditors())
    if (protection.canDomainEdit()) protection.setDomainEdit(false)
    changes.push(`Protected Lookups!${nkaddUserAgencyHeaderName} so only you and the spreadsheet owner can edit it.`)
  }
  return changes
}
