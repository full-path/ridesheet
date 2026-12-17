/**
 * @fileoverview Trip coordination workflow for NKADD and its partner agencies.
 *
 * Moves a trip between the three sheets that make up the coordination
 * lifecycle, driven by the `"Status"` column defined in constants_local.js:
 *
 * - **Trips** — trips that still need a way to be fulfilled. NKADD offers them
 *   to an agency here.
 * - **Claimed Trips** — an agency has accepted the trip and owns scheduling it.
 *   The trip waits here until the agency reports results.
 * - **Trip Archive** — results reported; the trip is done and available for
 *   reporting.
 *
 * Status transitions that move a row:
 *
 * | Sheet         | Status set to | Effect                                                      |
 * |---------------|---------------|-------------------------------------------------------------|
 * | Trips         | `Claimed`     | Moves to Claimed Trips, stamps `Claim TS`. Requires `Agency`. |
 * | Trips         | `Closed`      | Moves straight to Trip Archive. Requires `Trip Result`.       |
 * | Claimed Trips | `Returned`    | Moves back to Trips as `Needs Agency`; agency added to `Declined By`. |
 * | Claimed Trips | `Closed`      | Moves to Trip Archive. Requires `Trip Result`.                |
 *
 * Entering a `"Trip Result"` on Claimed Trips sets `Status` to `Closed` and
 * archives the trip in one step, so an agency reporting results never has to
 * touch the Status column.
 *
 * Every transition is also reachable programmatically — `nkaddClaimTrip_()`,
 * `nkaddDeclineTrip_()`, `nkaddReturnTrip_()`, and `nkaddReportResults_()` are
 * what the partner-agency dialog in `nkadd_partner_ui_local.js` calls, with
 * `nkaddClaimTrips_()` and `nkaddDeclineTrips_()` for several trips at once.
 * One trip is handled as a batch of one, so there is a single set of rules.
 *
 * All of those end in an underscore so `google.script.run` can't call them: the
 * browser must go through the `nkaddUi*` functions, which check that the user
 * may act for the agency. Keep the underscore on any new function that changes
 * trips and takes only plain values; a test checks this.
 *
 * Every change to the trip sheets runs under the script lock (`nkaddWithLock`),
 * so two agencies can't claim the same trip at once and no move shifts rows
 * underneath another. Moves never fail silently: `nkaddMoveTrips` reports every
 * failure and never leaves a trip on two sheets.
 *
 * Each action is recorded, with who took it, on the Trip Activity sheet
 * (nkadd_activity_local.js).
 */

/** @type {number} How long to wait for another update to finish before giving up, in ms. */
const nkaddLockTimeoutMs = 15000

/** @type {string} Shown when the script lock can't be acquired in time. */
const nkaddBusyMessage = "Another update to the trip sheets is in progress. Please try again in a moment."

/** @type {number} Longest decline reason or agency note accepted from the dialog, in characters. */
const nkaddMaxTextLength = 500

/** @type {string} Ends the message for an unexpected failure. */
const nkaddRefreshAdvice = "Refresh to check where things stand now. If this keeps happening, let NKADD know."

/**
 * Most trips one bulk action may cover. Apps Script stops any run after 6
 * minutes, and other agencies wait while a batch holds the lock. Raise this only
 * after timing it ("Time the trip board" in the testing spreadsheet).
 * @type {number}
 */
const nkaddMaxBulkTrips = 25

// ---------------------------------------------------------------------------
// onEdit triggers (wired up in on_edit_local.js)
// ---------------------------------------------------------------------------

/**
 * Handles a user edit to a `"Status"` cell on either the Trips or the
 * Claimed Trips sheet, performing the sheet-to-sheet move the new status
 * calls for. Statuses that do not move a row are left alone.
 * @param {GoogleAppsScript.Spreadsheet.Range} range - The edited Status cell.
 */
function nkaddStatusEditTrigger(range) {
  try {
    nkaddWithLock(() => nkaddHandleStatusEdit(range))
  } catch(e) { nkaddReportTriggerError(e) }
}

/**
 * The body of `nkaddStatusEditTrigger`, run while holding the script lock.
 * @param {GoogleAppsScript.Spreadsheet.Range} range - The edited Status cell.
 */
function nkaddHandleStatusEdit(range) {
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const sheet = range.getSheet()
  const sheetName = sheet.getName()
  const trip = getRangeValuesAsTable(getFullRow(range), {includeFormulaValues: false})[0]
  const status = range.getValue()
  // A multi-column paste can fire this after a sibling trigger already moved
  // the row, leaving us pointed at a blank or shifted row.
  if (!isCompleteTrip(trip)) return
  const logEdit = (action, details) =>
    nkaddLogActivity_(action, [trip["Trip ID"]], trip["Agency"], nkaddViaSheet, details)

  if (sheetName === "Trips") {
    if (status === nkaddStatusClaimed) {
      if (!trip["Agency"]) {
        range.setValue(nkaddStatusOffered)
        ss.toast(`Set an Agency before marking a trip "${nkaddStatusClaimed}".`, "Agency required", 8)
        return
      }
      nkaddExpectMoved(nkaddMoveToClaimed(sheet, [trip], trip["Agency"]))
      logEdit("Claimed")
      ss.toast(`Trip moved to "${nkaddClaimedSheetName}" for ${trip["Agency"]}.`, "Trip claimed", 5)
    } else if (status === nkaddStatusClosed) {
      if (!trip["Trip Result"]) {
        range.setValue(trip["Agency"] ? nkaddStatusOffered : nkaddStatusNeedsAgency)
        ss.toast(`Enter a Trip Result before marking a trip "${nkaddStatusClosed}".`, "Trip Result required", 8)
        return
      }
      nkaddExpectMoved(nkaddMoveToArchive(sheet, [trip]))
      logEdit("Results reported", trip["Trip Result"])
      ss.toast("Trip moved to Trip Archive.", "Trip closed", 5)
    } else if (status === nkaddStatusOffered || status === nkaddStatusDeclined) {
      logEdit(status)
    }
  } else if (sheetName === nkaddClaimedSheetName) {
    if (status === nkaddStatusReturned) {
      nkaddExpectMoved(nkaddMoveToTrips(sheet, [trip], trip["Agency"]))
      logEdit("Returned")
      ss.toast(`Trip returned to the Trips sheet as "${nkaddStatusNeedsAgency}".`, "Trip returned", 5)
    } else if (status === nkaddStatusClosed) {
      if (!trip["Trip Result"]) {
        range.setValue(nkaddStatusClaimed)
        ss.toast(`Enter a Trip Result before marking a trip "${nkaddStatusClosed}".`, "Trip Result required", 8)
        return
      }
      nkaddExpectMoved(nkaddMoveToArchive(sheet, [trip]))
      logEdit("Results reported", trip["Trip Result"])
      ss.toast("Trip moved to Trip Archive.", "Trip closed", 5)
    }
  }
}

/**
 * Handles a user edit to a `"Trip Result"` cell on the Claimed Trips sheet.
 * Reporting a result is what closes a trip, so this sets `Status` to
 * `"Closed"` and archives the row. Clearing the cell does nothing.
 * @param {GoogleAppsScript.Spreadsheet.Range} range - The edited Trip Result cell.
 */
function nkaddTripResultEditTrigger(range) {
  try {
    if (range.getSheet().getName() !== nkaddClaimedSheetName) return
    if (isBlankCell(range.getValue())) return
    nkaddWithLock(() => {
      // See the note in nkaddHandleStatusEdit about multi-column pastes.
      const trip = getRangeValuesAsTable(getFullRow(range), {includeFormulaValues: false})[0]
      if (!isCompleteTrip(trip)) return
      nkaddExpectMoved(nkaddMoveToArchive(range.getSheet(), [trip]))
      nkaddLogActivity_("Results reported", [trip["Trip ID"]], trip["Agency"], nkaddViaSheet, trip["Trip Result"])
      SpreadsheetApp.getActiveSpreadsheet().toast(
        "Results recorded. Trip moved to Trip Archive.", "Trip closed", 5
      )
    })
  } catch(e) { nkaddReportTriggerError(e) }
}

/**
 * Tells the person editing the sheet that their edit didn't move the trip.
 * The edited cell keeps its new value, so editing it again retries the move.
 * @param {Error} e - The error thrown while handling the edit.
 */
function nkaddReportTriggerError(e) {
  if (!e.busy) logError(e)
  const message = e.busy
    ? nkaddBusyMessage
    : e.userMessage || "Something went wrong moving this trip, so it wasn't moved."
  SpreadsheetApp.getActiveSpreadsheet().toast(
    `${message} Edit the cell again to retry.`, "Trip not moved", 10
  )
}

// ---------------------------------------------------------------------------
// Sheet-to-sheet moves
// ---------------------------------------------------------------------------

/**
 * Moves trips from Trips to the Claimed Trips sheet, setting `Status` to
 * `"Claimed"`, recording the claiming agency, and stamping `"Claim TS"`.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The Trips sheet.
 * @param {Object[]} trips - Row objects read from it under the current lock.
 * @param {string} agency - The agency claiming the trips.
 * @param {string} [agencyNotes] - Optional note from the claiming agency.
 * @returns {Map<string, Error|null>} See `nkaddMoveTrips()`.
 */
function nkaddMoveToClaimed(sheet, trips, agency, agencyNotes) {
  const fields = {"Status": nkaddStatusClaimed, "Agency": agency, "Claim TS": new Date()}
  if (agencyNotes) fields["Agency Notes"] = agencyNotes
  return nkaddMoveTrips(sheet, trips, nkaddClaimedSheetName, () => fields)
}

/**
 * Moves trips from Claimed Trips back to the Trips sheet as `"Needs Agency"`.
 * The returning agency is appended to `"Declined By"` so it is not offered the
 * same trip again, and `Agency` / `Claim TS` are cleared.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The Claimed Trips sheet.
 * @param {Object[]} trips - Row objects read from it under the current lock.
 * @param {string} agency - The agency giving the trips back.
 * @returns {Map<string, Error|null>} See `nkaddMoveTrips()`.
 */
function nkaddMoveToTrips(sheet, trips, agency) {
  return nkaddMoveTrips(sheet, trips, "Trips", trip => ({
    "Status": nkaddStatusNeedsAgency,
    "Agency": null,
    "Claim TS": null,
    "Agency Notes": null,
    "Declined By": nkaddAddToDeclinedBy(trip["Declined By"], agency),
  }))
}

/**
 * Moves trips to Trip Archive with `Status` set to `"Closed"` and an
 * `"Archive TS"` stamp. Works from either Trips or Claimed Trips; columns the
 * archive does not have (such as `"Claim TS"`) are dropped.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The sheet they are on.
 * @param {Object[]} trips - Row objects read from it under the current lock.
 * @param {Object} [results] - Values to record as part of the move, such as
 *   `"Trip Result"`. Passing them here rather than writing them to the row
 *   first means a failed move can't leave a half-closed trip behind.
 * @returns {Map<string, Error|null>} See `nkaddMoveTrips()`.
 */
function nkaddMoveToArchive(sheet, trips, results = {}) {
  return nkaddMoveTrips(sheet, trips, "Trip Archive", () =>
    ({...results, "Status": nkaddStatusClosed, "Archive TS": new Date()}))
}

/**
 * Moves trips to another sheet in one batch: one write, one delete and one
 * round of formatting, however many there are.
 *
 * A trip is never left on both sheets. The new rows are read back to confirm
 * them before the originals are deleted, and if deleting fails, the new rows of
 * any trips still on the source sheet are removed again. Callers must hold the
 * script lock (`nkaddWithLock`) and must have read `trips` while holding it, so
 * no other move can shift rows in between.
 *
 * `0` and `false` are copied as-is (core `createRow()` blanks them), and
 * formula-driven destination columns are left empty for their formulas to fill.
 * A trip whose ID is already on the destination sheet is refused, and so is one
 * with information for a configured column the destination sheet has lost. The
 * other trips still move.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sourceSheet - Where the trips are.
 * @param {Object[]} trips - Row objects, as read by `getRangeValuesAsTable()`.
 * @param {string} destSheetName - The destination sheet.
 * @param {function(Object): Object} getExtraFields - Given a trip, returns the
 *   field values to merge in before writing.
 * @returns {Map<string, Error|null>} For each Trip ID, why it wasn't moved, or
 *   `null` if it was.
 * @throws {Error} When the batch as a whole couldn't be written.
 */
function nkaddMoveTrips(sourceSheet, trips, destSheetName, getExtraFields) {
  const destSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(destSheetName)
  if (!destSheet) throw new Error(`The "${destSheetName}" sheet is missing.`)
  if (!trips.every(trip => trip && trip["Trip ID"])) {
    throw new Error(`A trip on the ${sourceSheet.getName()} sheet has no Trip ID.`)
  }
  const headerNames = getSheetHeaderNames(destSheet, {forceRefresh: true})
  const headerFormulas = cachedHeaderFormulas[destSheetName]
  const idColumn = headerNames ? headerNames.indexOf("Trip ID") + 1 : 0
  if (!idColumn) throw new Error(`${destSheetName} has no Trip ID column.`)
  const destIds = new Set(nkaddTimeStep("Check for duplicates", () =>
    destSheet.getRange(1, idColumn, destSheet.getLastRow(), 1).getValues().flat().map(String)))
  const missingColumns = Object.keys(getConfiguredColumns()[destSheetName] || {})
    .filter(name => !headerNames.includes(name))

  const outcomes = new Map()
  const moves = []
  trips.forEach(trip => {
    const id = String(trip["Trip ID"])
    const data = {...trip, ...getExtraFields(trip)}
    const error = nkaddGetMoveProblem(id, data, destSheetName, destIds, missingColumns)
    outcomes.set(id, error)
    if (error) return
    moves.push({id: id, trip: trip, values: headerNames.map((name, i) => {
      const isFormulaColumn = !!headerFormulas[i] || name.toString()[0] === "|"
      const value = data[name]
      return isFormulaColumn || value === undefined || value === "" ? null : nkaddPlainText(value)
    })})
  })
  if (!moves.length) return outcomes

  const firstRow = nkaddTimeStep("Add rows", () => {
    const position = nkaddAppendRows(destSheet, moves.map(move => move.values))
    const added = destSheet.getRange(position, idColumn, moves.length, 1).getValues().flat().map(String)
    if (added.join() !== moves.map(move => move.id).join()) {
      throw new Error(
        `Couldn't confirm trips ${moves.map(move => move.id).join(", ")} on ${destSheetName} ` +
        `(from row ${position}, found "${added.join(", ")}"); the originals were left in place.`
      )
    }
    return position
  })

  try {
    nkaddTimeStep("Delete old rows", () => {
      nkaddDeleteRows(sourceSheet, moves.map(move => move.trip._rowPosition))
      SpreadsheetApp.flush()   // so a refusal shows up here, not after the undo below is out of reach
    })
  } catch(e) {
    nkaddUndoUnfinishedMoves(sourceSheet, destSheet, moves, firstRow).forEach(id => outcomes.set(id, e))
  }

  // New rows don't always pick up formatting. The moves have already succeeded,
  // so a formatting failure is logged rather than reported.
  const movedCount = moves.filter(move => !outcomes.get(move.id)).length
  if (movedCount) {
    try {
      nkaddTimeStep("Format new rows", () => nkaddFormatNewRows(destSheet, firstRow, movedCount))
    } catch(e) { logError(e) }
  }
  return outcomes
}

/**
 * Checks whether a trip can safely go to the destination sheet.
 * @param {string} id - The Trip ID.
 * @param {Object} data - The values that would be written, by column name.
 * @param {string} destSheetName - The destination sheet.
 * @param {Set<string>} destIds - The Trip IDs already there.
 * @param {string[]} missingColumns - Configured columns the sheet has lost.
 *   Columns it isn't meant to have are dropped on purpose and aren't listed.
 * @returns {Error|null} Why it can't be moved, or `null` if it can.
 */
function nkaddGetMoveProblem(id, data, destSheetName, destIds, missingColumns) {
  if (destIds.has(id)) {
    return nkaddUserError(
      `Trip ${id} is already on the ${destSheetName} sheet, so it wasn't moved. Ask NKADD to remove the duplicate.`
    )
  }
  const lost = missingColumns.filter(name => data[name] !== undefined && !isBlankCell(data[name]))
  if (lost.length) {
    return nkaddUserError(
      `The ${destSheetName} sheet is missing ${lost.map(name => `"${name}"`).join(", ")}, ` +
      "so this trip wasn't moved, to avoid losing that information. " +
      'Ask NKADD to run "NKADD Coordination → Set up coordination sheets".'
    )
  }
  return null
}

/**
 * After a failed delete, removes the new rows of trips that are still on the
 * source sheet, so no trip is left on both.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sourceSheet - Where the trips came from.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} destSheet - Where the new rows are.
 * @param {{id: string}[]} moves - The trips, in the order their rows were added.
 * @param {number} firstRow - The first new row.
 * @returns {string[]} The IDs of the trips that did not move.
 */
function nkaddUndoUnfinishedMoves(sourceSheet, destSheet, moves, firstRow) {
  let unfinished = moves
  try {
    const idColumn = getSheetHeaderNames(sourceSheet, {forceRefresh: true}).indexOf("Trip ID") + 1
    const stillThere = new Set(
      sourceSheet.getRange(1, idColumn, sourceSheet.getLastRow(), 1).getValues().flat().map(String))
    unfinished = moves.filter(move => stillThere.has(move.id))
    nkaddDeleteRows(destSheet, unfinished.map(move => firstRow + moves.indexOf(move)))
    SpreadsheetApp.flush()
  } catch(e) {
    logError(e)
    console.error(`These trips may now be on both ${sourceSheet.getName()} and ${destSheet.getName()}: ` +
      unfinished.map(move => move.id).join(", "))
  }
  return unfinished.map(move => move.id)
}

/**
 * Throws the error from a move of a single trip, if there was one.
 * @param {Map<string, Error|null>} outcomes - What the move returned.
 */
function nkaddExpectMoved(outcomes) {
  outcomes.forEach(error => { if (error) throw error })
}

/**
 * Writes rows below the last one, all in one call.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The sheet to add to.
 * @param {Array[]} rows - One array of values per row, across the whole sheet.
 * @returns {number} The position of the first new row.
 */
function nkaddAppendRows(sheet, rows) {
  const firstRow = sheet.getLastRow() + 1
  const shortfall = firstRow + rows.length - 1 - sheet.getMaxRows()
  if (shortfall > 0) sheet.insertRowsAfter(sheet.getMaxRows(), shortfall)
  const range = sheet.getRange(firstRow, 1, rows.length, rows[0].length)
  // A strict dropdown rule makes setValues() refuse the whole batch over one old
  // value. nkaddFormatNewRows() puts the rules back.
  range.clearDataValidations()
  range.setValues(rows)
  return firstRow
}

/**
 * Deletes rows from the bottom up, so the ones still to go don't shift.
 * Neighboring rows go in one call. Like core `safelyDeleteRow()`, this keeps a
 * spare row at the end, because Sheets won't delete the last one.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The sheet to delete from.
 * @param {number[]} rowPositions - The rows to delete, in any order.
 */
function nkaddDeleteRows(sheet, rowPositions) {
  if (!rowPositions.length) return
  const lastRow = sheet.getLastRow()
  if (sheet.getMaxRows() === lastRow) sheet.insertRowAfter(lastRow)
  const blocks = []
  ;[...rowPositions].sort((a, b) => b - a).forEach(position => {
    const block = blocks[blocks.length - 1]
    if (block && block.start === position + 1) {
      block.start = position
      block.count++
    } else {
      blocks.push({start: position, count: 1})
    }
  })
  blocks.forEach(block => sheet.deleteRows(block.start, block.count))
}

/**
 * Gives newly added rows their number formats and dropdown rules in a few calls.
 * Core `applySheetFormatsAndValidation()` goes column by column, which took
 * about 8 seconds per trip.
 *
 * Number formats come from the column configuration. Dropdown rules are copied
 * from the row above, without its colors or other styling, so the first rows
 * below the headers are left to the core function.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The sheet with the new rows.
 * @param {number} firstRow - The first new row.
 * @param {number} count - How many there are. They must be the sheet's last rows.
 */
function nkaddFormatNewRows(sheet, firstRow, count) {
  if (firstRow <= 2) {
    applySheetFormatsAndValidation(sheet, firstRow)
    return
  }
  const columns = getConfiguredColumns()[sheet.getName()] || {}
  const headerNames = getSheetHeaderNames(sheet)
  const rows = sheet.getRange(firstRow, 1, count, headerNames.length)
  const formats = rows.getNumberFormats().map(current =>
    headerNames.map((name, i) => (columns[name] || {}).numberFormat || current[i]))
  rows.setFontWeight("normal")
  rows.setNumberFormats(formats)
  sheet.getRange(firstRow - 1, 1, 1, headerNames.length)
    .copyTo(rows, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false)
}

/**
 * Writes field values to a trip's row by column name. Unlike
 * `setValuesByHeaderNames()`, a failure throws instead of being swallowed, and
 * nothing is written unless every column exists.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The sheet the trip is on.
 * @param {number} rowPosition - The trip's row.
 * @param {Object} fields - Values keyed by column name; `null` clears the cell.
 */
function nkaddSetTripFields(sheet, rowPosition, fields) {
  nkaddTimeStep("Update trip", () => {
    const headerNames = getSheetHeaderNames(sheet) || []
    const names = Object.keys(fields)
    const missing = names.find(name => !headerNames.includes(name))
    if (missing) throw new Error(`${sheet.getName()} has no "${missing}" column.`)
    names.forEach(name => {
      sheet.getRange(rowPosition, headerNames.indexOf(name) + 1)
        .setValue(fields[name] === null ? "" : nkaddPlainText(fields[name]))
    })
  })
}

// ---------------------------------------------------------------------------
// Programmatic entry points, used by the partner-agency dialog
// ---------------------------------------------------------------------------

/**
 * Claims a trip on behalf of an agency and moves it to Claimed Trips. The trip
 * must still be offered to this agency or open to it in the pool.
 * @param {string} tripId - The `"Trip ID"` of the trip to claim.
 * @param {string} agency - The claiming agency.
 * @param {string} [agencyNotes] - Optional note from the claiming agency.
 * @returns {{ok: boolean, message: string}} Result suitable for display in the dialog.
 */
function nkaddClaimTrip_(tripId, agency, agencyNotes) {
  return nkaddRunTripAction("claiming that trip", [tripId], agency, () =>
    nkaddClaimFound_([tripId], agency, nkaddCheckText("note", agencyNotes)).get(tripId))
}

/**
 * Claims several trips in one batch. A trip that can't be claimed, say because
 * another agency got it first, doesn't stop the rest.
 * @param {string[]} tripIds - The trips to claim.
 * @param {string} agency - The claiming agency.
 * @returns {{ok: boolean, message: string}} `ok` only if every trip was claimed.
 */
function nkaddClaimTrips_(tripIds, agency) {
  return nkaddRunBulkAction("claiming those trips", tripIds, agency, "claimed", ids =>
    nkaddClaimFound_(ids, agency, ""))
}

/**
 * The work of claiming, run while holding the script lock.
 * @param {string[]} tripIds - The trips to claim.
 * @param {string} agency - The claiming agency.
 * @param {string} notes - Note from the agency, already checked.
 * @returns {Map<string, {ok: boolean, message: string}>} The outcome of each trip.
 */
function nkaddClaimFound_(tripIds, agency, notes) {
  return nkaddActOnTrips("Trips", tripIds, trip => nkaddGetOfferProblem(trip, agency), (sheet, trips) => {
    const outcomes = nkaddMoveToClaimed(sheet, trips, agency, notes)
    nkaddLogActivity_("Claimed", nkaddGetMovedIds(outcomes), agency, nkaddViaBoard, notes)
    return outcomes
  }, `Claimed. The trip is now on the ${nkaddClaimedSheetName} sheet.`)
}

/**
 * Declines a trip on behalf of an agency. The trip stays on the Trips sheet
 * with `Agency` cleared and the declining agency appended to `"Declined By"`
 * so NKADD can offer it elsewhere. A trip that was offered to the agency
 * becomes `"Declined"`; an open-pool trip that was never assigned keeps its
 * `"Needs Agency"` status, since nothing about its state has changed except
 * that one more agency has passed on it.
 * @param {string} tripId - The `"Trip ID"` of the trip being declined.
 * @param {string} agency - The declining agency.
 * @param {string} [reason] - Optional reason, appended to the trip's Notes.
 * @returns {{ok: boolean, message: string}} Result suitable for display in the dialog.
 */
function nkaddDeclineTrip_(tripId, agency, reason) {
  return nkaddRunTripAction("declining that trip", [tripId], agency, () =>
    nkaddDeclineFound_([tripId], agency, nkaddCheckText("reason", reason)).get(tripId))
}

/**
 * Declines several trips in one batch, like `nkaddDeclineTrip_()` for each.
 * @param {string[]} tripIds - The trips being declined.
 * @param {string} agency - The declining agency.
 * @param {string} [reason] - Optional reason, appended to each trip's Notes.
 * @returns {{ok: boolean, message: string}} `ok` only if every trip was declined.
 */
function nkaddDeclineTrips_(tripIds, agency, reason) {
  return nkaddRunBulkAction("declining those trips", tripIds, agency, "declined", ids =>
    nkaddDeclineFound_(ids, agency, nkaddCheckText("reason", reason)))
}

/**
 * The work of declining, run while holding the script lock.
 * @param {string[]} tripIds - The trips being declined.
 * @param {string} agency - The declining agency.
 * @param {string} reason - Why, already checked; may be blank.
 * @returns {Map<string, {ok: boolean, message: string}>} The outcome of each trip.
 */
function nkaddDeclineFound_(tripIds, agency, reason) {
  return nkaddActOnTrips("Trips", tripIds, trip => nkaddGetOfferProblem(trip, agency), (sheet, trips) => {
    trips.forEach(trip => {
      const keepsStatus = trip["Status"] === nkaddStatusNeedsAgency
      const fields = {
        "Status": keepsStatus ? nkaddStatusNeedsAgency : nkaddStatusDeclined,
        "Agency": null,
        "Declined By": nkaddAddToDeclinedBy(trip["Declined By"], agency),
      }
      if (reason) fields["Notes"] = [trip["Notes"], `${agency} declined: ${reason}`].filter(Boolean).join(" | ")
      nkaddSetTripFields(sheet, trip._rowPosition, fields)
    })
    const outcomes = new Map(trips.map(trip => [String(trip["Trip ID"]), null]))
    nkaddLogActivity_("Declined", [...outcomes.keys()], agency, nkaddViaBoard, reason)
    return outcomes
  }, "Declined. NKADD can now offer this trip to another agency.")
}

/**
 * Gives a claimed trip back to the pool, moving it from Claimed Trips to Trips.
 * Only the agency holding the trip can return it.
 * @param {string} tripId - The `"Trip ID"` of the trip to return.
 * @param {string} agency - The agency giving the trip back.
 * @returns {{ok: boolean, message: string}} Result suitable for display in the dialog.
 */
function nkaddReturnTrip_(tripId, agency) {
  return nkaddRunTripAction("returning that trip", [tripId], agency, () =>
    nkaddActOnTrips(nkaddClaimedSheetName, [tripId], trip => nkaddGetHolderProblem(trip, agency), (sheet, trips) => {
      const outcomes = nkaddMoveToTrips(sheet, trips, agency)
      nkaddLogActivity_("Returned", nkaddGetMovedIds(outcomes), agency, nkaddViaBoard)
      return outcomes
    }, "Returned. NKADD will offer this trip to another agency.").get(tripId))
}

/**
 * Records the outcome of a claimed trip and archives it. Only the agency
 * holding the trip can report on it.
 * @param {string} tripId - The `"Trip ID"` of the trip being reported on.
 * @param {string} agency - The reporting agency.
 * @param {Object} results - Values to record with the archived trip, keyed by
 *   column name (e.g. `"Trip Result"`, `"Actual PU Time"`, `"Actual DO Time"`).
 * @returns {{ok: boolean, message: string}} Result suitable for display in the dialog.
 */
function nkaddReportResults_(tripId, agency, results) {
  if (!results || !results["Trip Result"]) {
    return {ok: false, message: "Choose a trip result first."}
  }
  return nkaddRunTripAction("recording those results", [tripId], agency, () => {
    if (!nkaddGetTripResults().includes(results["Trip Result"])) {
      return {
        ok: false,
        message: "That trip result isn't on the Trip Results list, so nothing was recorded. " +
          "Refresh and choose another, or ask NKADD to add it.",
      }
    }
    return nkaddActOnTrips(nkaddClaimedSheetName, [tripId], trip => nkaddGetHolderProblem(trip, agency), (sheet, trips) => {
      const outcomes = nkaddMoveToArchive(sheet, trips, results)
      nkaddLogActivity_("Results reported", nkaddGetMovedIds(outcomes), agency, nkaddViaBoard, results["Trip Result"])
      return outcomes
    }, "Results recorded. The trip moved to Trip Archive.").get(tripId)
  })
}

/**
 * Offers every selected trip on the Trips sheet to an agency, setting
 * `"Agency"` and moving `"Status"` to `"Offered"`. This is NKADD's side of the
 * workflow (ConOps 5.1, step 3) and is exposed on the NKADD Coordination menu.
 */
function nkaddOfferSelectedTrips() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet()
    const ui = safeGetUi()
    const sheet = ss.getActiveSheet()
    if (!nkaddGetUserAccess().isStaff) {
      ss.toast(
        `Only NKADD staff can offer trips: people listed as "email:${nkaddAllAgenciesValue}" ` +
          `in the ${nkaddUserAgencyHeaderName} column on the Lookups sheet.`,
        "Nothing offered", 10
      )
      return
    }
    if (sheet.getName() !== "Trips") {
      ss.toast("Select the trips to offer on the Trips sheet first.", "Nothing offered", 8)
      return
    }
    const agencies = nkaddGetAgencies()
    if (!agencies.length) {
      ss.toast("No agencies found. Add them to the Agencies column on the Lookups sheet.", "Nothing offered", 8)
      return
    }
    const response = ui.prompt(
      "Offer trips to an agency",
      `Which agency should these trips be offered to?\n\n${agencies.join("\n")}`,
      ui.ButtonSet.OK_CANCEL
    )
    if (response.getSelectedButton() !== ui.Button.OK) return
    const agency = agencies.find(name => name.toLowerCase() === response.getResponseText().trim().toLowerCase())
    if (!agency) {
      ui.alert(`"${response.getResponseText()}" is not a participating agency.`)
      return
    }

    // Read and write under the lock (not while the prompt was open), so an
    // agency's claim can't shift these rows between the read and the write.
    nkaddWithLock(() => {
      const selectedRows = getFullRows(sheet.getActiveRange())
      const trips = getRangeValuesAsTable(selectedRows, {includeFormulaValues: false})
        .filter(trip => isCompleteTrip(trip))
      if (!trips.length) {
        ss.toast("No complete trips were selected.", "Nothing offered", 8)
        return
      }
      trips.forEach(trip => {
        nkaddSetTripFields(sheet, trip._rowPosition, {"Status": nkaddStatusOffered, "Agency": agency})
      })
      nkaddLogActivity_("Offered", trips.map(trip => trip["Trip ID"]), agency, nkaddViaMenu)
      ss.toast(`${pluralize(trips.length, "trip")} offered to ${agency}.`, "Trips offered", 5)
    })
  } catch(e) {
    if (!e.busy) logError(e)
    SpreadsheetApp.getActiveSpreadsheet().toast(
      e.busy ? nkaddBusyMessage : "Something went wrong offering those trips. Check which ones changed, then try again.",
      "Offer incomplete", 10
    )
  }
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/**
 * Runs `action` while holding the script lock, so changes to the trip sheets
 * happen one at a time. Every function that reads a trip's row position and
 * then writes to or moves that row must do both inside one call to this.
 * @param {function(): *} action - The work to do while holding the lock.
 * @returns {*} Whatever `action` returns.
 * @throws {Error} With `busy: true` when another update holds the lock for
 *   longer than `nkaddLockTimeoutMs`; otherwise whatever `action` throws.
 */
function nkaddWithLock(action) {
  const lock = LockService.getScriptLock()
  if (!nkaddTimeStep("Wait for lock", () => lock.tryLock(nkaddLockTimeoutMs))) {
    const error = new Error(nkaddBusyMessage)
    error.busy = true
    throw error
  }
  try {
    const result = action()
    // Google holds writes back. Without this, the next person to get the lock
    // could still read the old values.
    nkaddTimeStep("Save changes", () => SpreadsheetApp.flush())
    return result
  } finally {
    lock.releaseLock()
  }
}

/**
 * Runs a dialog action under the script lock and turns any failure into an
 * `{ok: false, message}` the dialog can show. Unexpected errors are logged.
 * The message doesn't promise nothing changed, because a failure partway
 * through a move can't always be undone; it asks the agency to refresh.
 * @param {string} description - What was being attempted, e.g. "claiming that trip".
 * @param {string[]} tripIds - The trips being acted on; checked before `action` runs.
 * @param {string} agency - The acting agency; must be on the Agencies lookup.
 * @param {function(): {ok: boolean, message: string}} action - The work to do.
 * @returns {{ok: boolean, message: string}}
 */
function nkaddRunTripAction(description, tripIds, agency, action) {
  try {
    if (!tripIds.every(nkaddIsTripId)) throw nkaddUserError("That isn't a valid trip. Refresh and try again.")
    if (!nkaddGetAgencies().includes(agency)) {
      throw nkaddUserError("That agency isn't on the Agencies list, so nothing was changed.")
    }
    return nkaddWithLock(action)
  } catch(e) {
    if (e.busy) return {ok: false, message: e.message}
    logError(e)
    if (e.userMessage) return {ok: false, message: e.userMessage}
    return {
      ok: false,
      message: `Something went wrong ${description}. ${nkaddRefreshAdvice}`,
    }
  }
}

/**
 * Creates an error whose message is safe and useful to show to the user.
 * @param {string} message - What went wrong and what to do about it.
 * @returns {Error} An error with the message also in `userMessage`.
 */
function nkaddUserError(message) {
  const error = new Error(message)
  error.userMessage = message
  return error
}

/**
 * Returns `true` when a value from the dialog could be a Trip ID.
 * @param {*} value - The value to check.
 * @returns {boolean}
 */
function nkaddIsTripId(value) {
  return typeof value === "string" && value.trim() !== "" && value.length <= 100
}

/**
 * Checks optional free text from the dialog. Text over `nkaddMaxTextLength` is
 * refused rather than cut short, so nothing is lost without the user knowing.
 * @param {string} label - What the text is, for the error message, e.g. "reason".
 * @param {*} value - The text; `null` and `undefined` count as blank.
 * @returns {string} The trimmed text.
 */
function nkaddCheckText(label, value) {
  if (value === null || value === undefined) return ""
  if (typeof value !== "string") throw nkaddUserError(`That ${label} isn't valid text, so nothing was changed.`)
  const text = value.trim()
  if (text.length > nkaddMaxTextLength) {
    throw nkaddUserError(
      `That ${label} is ${text.length} characters long, so nothing was changed. ` +
      `Please keep it to ${nkaddMaxTextLength}.`
    )
  }
  return text
}

/**
 * Keeps text from being treated as a formula when it is written to a sheet, or
 * when the sheet is later opened in Excel. A leading apostrophe tells Sheets
 * to store what follows as plain text; it isn't part of the cell's value.
 * @param {*} value - The value about to be written.
 * @returns {*} The value, with an apostrophe added to risky text.
 */
function nkaddPlainText(value) {
  return typeof value === "string" && /^\s*[=+\-@]/.test(value) ? `'${value}` : value
}

/**
 * Runs an action on several trips, or on a batch of one, and describes what
 * happened to each. Call it while holding the script lock.
 * @param {string} sheetName - The sheet the trips should be on.
 * @param {string[]} tripIds - The trips to act on.
 * @param {function(Object): string} getProblem - Given a trip, returns why the
 *   action isn't allowed, or `""` if it is.
 * @param {function(GoogleAppsScript.Spreadsheet.Sheet, Object[]): Map<string, Error|null>} act -
 *   Does the work for the trips that passed, and returns each one's error or `null`.
 * @param {string} successMessage - The message for each trip that worked.
 * @returns {Map<string, {ok: boolean, message: string}>} The outcome of each trip.
 * @throws {Error} When the sheet is missing or can't be read, or `act` throws.
 */
function nkaddActOnTrips(sheetName, tripIds, getProblem, act, successMessage) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName)
  if (!sheet) throw new Error(`The "${sheetName}" sheet is missing.`)
  const rows = nkaddTimeStep("Find trips", () =>
    getRangeValuesAsTable(sheet.getDataRange(), {includeFormulaValues: false}))
  if (!rows) throw new Error(`Couldn't read the "${sheetName}" sheet.`)

  const outcomes = new Map()
  const refuse = (id, message) => outcomes.set(id, {ok: false, message: message})
  const trips = []
  tripIds.forEach(id => {
    const matches = rows.filter(row => String(row["Trip ID"]) === id)
    if (matches.length > 1) {
      // There's no telling which row was meant.
      const positions = matches.map(row => row._rowPosition).join(", ")
      console.error(`Trip ID ${id} is on ${sheetName} rows ${positions}.`)
      refuse(id, `${matches.length} rows on the ${sheetName} sheet share the Trip ID ${id} (rows ${positions}), ` +
        "so nothing was changed. Ask NKADD to fix the duplicates.")
    } else if (!matches.length) {
      refuse(id, `That trip is no longer on the ${sheetName} sheet.` +
        (sheetName === "Trips" ? " Another agency may have claimed it." : ""))
    } else {
      const problem = getProblem(matches[0])
      if (problem) refuse(id, problem)
      else trips.push(matches[0])
    }
  })
  if (!trips.length) return outcomes

  act(sheet, trips).forEach((error, id) => {
    if (!error) {
      outcomes.set(id, {ok: true, message: successMessage})
    } else {
      logError(error)
      refuse(id, error.userMessage || `Something went wrong with that trip. ${nkaddRefreshAdvice}`)
    }
  })
  return outcomes
}

/**
 * Runs an action on a list of trips from the dialog and sums up the results in
 * one message. The whole list is refused if any ID is invalid or there are more
 * than `nkaddMaxBulkTrips`.
 * @param {string} description - What was being attempted, e.g. "claiming those trips".
 * @param {string[]} tripIds - Trip IDs to act on. Repeats are ignored.
 * @param {string} agency - The acting agency.
 * @param {string} verb - Past-tense verb for the summary ("claimed", "declined").
 * @param {function(string[]): Map<string, {ok: boolean, message: string}>} action -
 *   The work to do while holding the lock.
 * @returns {{ok: boolean, message: string, done: string[]|undefined, failed: {id: string, message: string}[]|undefined}}
 *   `ok` only if every trip succeeded.
 */
function nkaddRunBulkAction(description, tripIds, agency, verb, action) {
  const ids = Array.isArray(tripIds) ? [...new Set(tripIds)] : []
  if (!ids.length) return {ok: false, message: "No trips were selected."}
  if (!ids.every(nkaddIsTripId)) {
    return {ok: false, message: "That selection isn't valid, so nothing was changed. Refresh and try again."}
  }
  if (ids.length > nkaddMaxBulkTrips) {
    return {
      ok: false,
      message: `${ids.length} trips is too many at once, so nothing was changed. Select up to ${nkaddMaxBulkTrips}.`,
    }
  }
  return nkaddRunTripAction(description, ids, agency, () => {
    const outcomes = action(ids)
    const failed = ids.filter(id => !outcomes.get(id).ok)
    const count = n => `${n} trip${n === 1 ? "" : "s"}`
    const summary = `${count(ids.length - failed.length)} ${verb}`
    if (!failed.length) return {ok: true, message: `${summary}.`, done: ids, failed: []}
    return {
      ok: false,
      message: `${summary}; ${count(failed.length)} could not be: ${failed.join(", ")}. ${outcomes.get(failed[0]).message}`,
      done: ids.filter(id => outcomes.get(id).ok),
      failed: failed.map(id => ({id: id, message: outcomes.get(id).message})),
    }
  })
}

/**
 * The IDs of the trips a move succeeded for.
 * @param {Map<string, Error|null>} outcomes - What the move returned.
 * @returns {string[]}
 */
function nkaddGetMovedIds(outcomes) {
  return [...outcomes.keys()].filter(id => !outcomes.get(id))
}

/**
 * Explains why an agency can't claim or decline a trip.
 * @param {Object} trip - A trip row object from the Trips sheet.
 * @param {string} agency - The agency.
 * @returns {string} The reason, or `""` if it can.
 */
function nkaddGetOfferProblem(trip, agency) {
  return nkaddIsOfferedTo(trip, agency) || nkaddIsOpenTo(trip, agency) ? ""
    : "That trip is no longer available to you. Refresh to see the latest trips."
}

/**
 * Explains why an agency can't return or report on a claimed trip.
 * @param {Object} trip - A trip row object from the Claimed Trips sheet.
 * @param {string} agency - The agency.
 * @returns {string} The reason, or `""` if it can.
 */
function nkaddGetHolderProblem(trip, agency) {
  return trip["Agency"] === agency ? "" : "That trip is held by another agency. Refresh to see the latest trips."
}

/**
 * Returns `true` when a Trips-sheet trip is offered to `agency` specifically.
 * @param {Object} trip - A trip row object.
 * @param {string} agency - The agency.
 * @returns {boolean}
 */
function nkaddIsOfferedTo(trip, agency) {
  return trip["Status"] === nkaddStatusOffered && trip["Agency"] === agency
}

/**
 * Returns `true` when a Trips-sheet trip is in the open pool and `agency`
 * hasn't already passed on it.
 * @param {Object} trip - A trip row object.
 * @param {string} agency - The agency.
 * @returns {boolean}
 */
function nkaddIsOpenTo(trip, agency) {
  return !trip["Agency"] &&
    [nkaddStatusNeedsAgency, nkaddStatusDeclined].includes(trip["Status"]) &&
    !nkaddHasDeclined(trip["Declined By"], agency)
}

/**
 * Appends an agency to a comma-separated `"Declined By"` value, ignoring
 * agencies that are already listed.
 * @param {string} existing - The current `"Declined By"` cell value.
 * @param {string} agency - The agency to add.
 * @returns {string} The updated comma-separated list.
 */
function nkaddAddToDeclinedBy(existing, agency) {
  const agencies = (existing || "").toString().split(",").map(name => name.trim()).filter(Boolean)
  if (agency && !agencies.includes(agency)) agencies.push(agency)
  return agencies.join(", ")
}

/**
 * Returns the participating agency list from the Lookups sheet. If the list is
 * missing or empty this returns an empty list rather than built-in names, so
 * trips can't go to agencies NKADD has removed.
 * @returns {string[]}
 */
function nkaddGetAgencies() {
  return nkaddGetLookupValues("lookupAgencies", [])
}

/**
 * Returns the trip status list from the Lookups sheet, falling back to
 * `nkaddTripStatuses` (constants_local.js).
 * @returns {string[]}
 */
function nkaddGetTripStatuses() {
  return nkaddGetLookupValues("lookupTripStatuses", nkaddTripStatuses)
}

/**
 * Returns the trip result list from the Lookups sheet, falling back to an
 * empty list so callers can decide what to show.
 * @returns {string[]}
 */
function nkaddGetTripResults() {
  return nkaddGetLookupValues("lookupTripResults", [])
}

/**
 * Reads the non-blank values of a single-column named range.
 * @param {string} namedRange - The named range to read.
 * @param {string[]} fallback - Values to return when the range is missing or empty.
 * @returns {string[]}
 */
function nkaddGetLookupValues(namedRange, fallback) {
  try {
    const range = SpreadsheetApp.getActiveSpreadsheet().getRangeByName(namedRange)
    if (!range) return fallback
    const values = getInBoundsRange(range).getValues().flat()
      .filter(value => !isBlankCell(value))
      .map(value => value.toString())
    return values.length ? values : fallback
  } catch(e) {
    logError(e)
    return fallback
  }
}
