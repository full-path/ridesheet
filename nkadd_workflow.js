/**
 * @fileoverview Trip coordination workflow for the NKADD regional demo.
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
 * Every transition is also reachable programmatically — `nkaddClaimTrip()`,
 * `nkaddDeclineTrip()`, `nkaddReturnTrip()`, and `nkaddReportResults()` are
 * what the partner-agency dialog in `nkadd_partner_ui.js` calls.
 *
 * Every change to the trip sheets runs under the script lock (`nkaddWithLock`),
 * so two agencies can't claim the same trip at once and no move shifts rows
 * underneath another. Moves never fail silently: `nkaddMoveRow` throws on any
 * failure and never leaves a trip on two sheets.
 */

/** @type {number} How long to wait for another update to finish before giving up, in ms. */
const nkaddLockTimeoutMs = 15000

/** @type {string} Shown when the script lock can't be acquired in time. */
const nkaddBusyMessage = "Another update to the trip sheets is in progress. Please try again in a moment."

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
  const tripRow = getFullRow(range)
  const trip = getRangeValuesAsTable(tripRow, {includeFormulaValues: false})[0]
  const status = range.getValue()
  // A multi-column paste can fire this after a sibling trigger already moved
  // the row, leaving us pointed at a blank or shifted row.
  if (!isCompleteTrip(trip)) return

  if (sheetName === "Trips") {
    if (status === nkaddStatusClaimed) {
      if (!trip["Agency"]) {
        range.setValue(nkaddStatusOffered)
        ss.toast(`Set an Agency before marking a trip "${nkaddStatusClaimed}".`, "Agency required", 8)
        return
      }
      nkaddMoveToClaimed(tripRow, trip["Agency"])
      ss.toast(`Trip moved to "${nkaddClaimedSheetName}" for ${trip["Agency"]}.`, "Trip claimed", 5)
    } else if (status === nkaddStatusClosed) {
      if (!trip["Trip Result"]) {
        range.setValue(trip["Agency"] ? nkaddStatusOffered : nkaddStatusNeedsAgency)
        ss.toast(`Enter a Trip Result before marking a trip "${nkaddStatusClosed}".`, "Trip Result required", 8)
        return
      }
      nkaddMoveToArchive(tripRow)
      ss.toast("Trip moved to Trip Archive.", "Trip closed", 5)
    }
  } else if (sheetName === nkaddClaimedSheetName) {
    if (status === nkaddStatusReturned) {
      nkaddMoveToTrips(tripRow, trip["Agency"])
      ss.toast(`Trip returned to the Trips sheet as "${nkaddStatusNeedsAgency}".`, "Trip returned", 5)
    } else if (status === nkaddStatusClosed) {
      if (!trip["Trip Result"]) {
        range.setValue(nkaddStatusClaimed)
        ss.toast(`Enter a Trip Result before marking a trip "${nkaddStatusClosed}".`, "Trip Result required", 8)
        return
      }
      nkaddMoveToArchive(tripRow)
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
      const tripRow = getFullRow(range)
      // See the note in nkaddHandleStatusEdit about multi-column pastes.
      if (!isCompleteTrip(getRangeValuesAsTable(tripRow, {includeFormulaValues: false})[0])) return
      nkaddMoveToArchive(tripRow)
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
    : "Something went wrong moving this trip, so it wasn't moved."
  SpreadsheetApp.getActiveSpreadsheet().toast(
    `${message} Edit the cell again to retry.`, "Trip not moved", 10
  )
}

// ---------------------------------------------------------------------------
// Sheet-to-sheet moves
// ---------------------------------------------------------------------------

/**
 * Moves a trip row from Trips to the Claimed Trips sheet, setting `Status` to
 * `"Claimed"`, recording the claiming agency, and stamping `"Claim TS"`.
 * @param {GoogleAppsScript.Spreadsheet.Range} tripRow - Full-row range on Trips.
 * @param {string} agency - The agency claiming the trip.
 * @param {string} [agencyNotes] - Optional note from the claiming agency.
 */
function nkaddMoveToClaimed(tripRow, agency, agencyNotes) {
  const destSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nkaddClaimedSheetName)
  let extraFields = {
    "Status": nkaddStatusClaimed,
    "Agency": agency,
    "Claim TS": new Date(),
  }
  if (agencyNotes) extraFields["Agency Notes"] = agencyNotes
  nkaddMoveRow(tripRow, destSheet, extraFields)
}

/**
 * Moves a trip row from Claimed Trips back to the Trips sheet as
 * `"Needs Agency"`. The returning agency is appended to `"Declined By"` so it
 * is not offered the same trip again, and `Agency` / `Claim TS` are cleared.
 * @param {GoogleAppsScript.Spreadsheet.Range} tripRow - Full-row range on Claimed Trips.
 * @param {string} agency - The agency giving the trip back.
 */
function nkaddMoveToTrips(tripRow, agency) {
  const trip = getRangeValuesAsTable(tripRow, {includeFormulaValues: false})[0]
  const destSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Trips")
  nkaddMoveRow(tripRow, destSheet, {
    "Status": nkaddStatusNeedsAgency,
    "Agency": null,
    "Claim TS": null,
    "Agency Notes": null,
    "Declined By": nkaddAddToDeclinedBy(trip["Declined By"], agency),
  })
}

/**
 * Moves a trip row to Trip Archive with `Status` set to `"Closed"` and an
 * `"Archive TS"` stamp. Works from either Trips or Claimed Trips; columns the
 * archive does not have (such as `"Claim TS"`) are dropped.
 * @param {GoogleAppsScript.Spreadsheet.Range} tripRow - Full-row range to archive.
 * @param {Object} [results] - Values to record as part of the move, such as
 *   `"Trip Result"`. Passing them here rather than writing them to the row
 *   first means a failed move can't leave a half-closed trip behind.
 */
function nkaddMoveToArchive(tripRow, results = {}) {
  const destSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Trip Archive")
  nkaddMoveRow(tripRow, destSheet, {
    ...results,
    "Status": nkaddStatusClosed,
    "Archive TS": new Date(),
  })
}

/**
 * Moves a trip row to another sheet. Unlike core `moveRow()`, every failure
 * throws, and the trip is never left on both sheets: the appended row is read
 * back to confirm it before the original is deleted, and removed again if that
 * delete fails. Callers must hold the script lock (`nkaddWithLock`) so no other
 * move can shift rows in between.
 *
 * `0` and `false` are copied as-is (core `createRow()` blanks them), and
 * formula-driven destination columns are left empty for their formulas to fill.
 * @param {GoogleAppsScript.Spreadsheet.Range} sourceRow - Full-row range to move.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} destSheet - The destination sheet.
 * @param {Object} extraFields - Field values to merge in before writing.
 */
function nkaddMoveRow(sourceRow, destSheet, extraFields) {
  if (!destSheet) throw new Error("The destination sheet for this move is missing.")
  const sourceSheet = sourceRow.getSheet()
  const trip = getRangeValuesAsTable(sourceRow, {includeFormulaValues: false})[0]
  if (!trip || !trip["Trip ID"]) {
    throw new Error(`No trip found at ${sourceSheet.getName()} row ${sourceRow.getRow()}.`)
  }
  const data = {...trip, ...extraFields}

  const headerNames = getSheetHeaderNames(destSheet, {forceRefresh: true})
  const headerFormulas = cachedHeaderFormulas[destSheet.getName()]
  const idColumn = headerNames ? headerNames.indexOf("Trip ID") + 1 : 0
  if (!idColumn) throw new Error(`${destSheet.getName()} has no Trip ID column.`)
  const rowValues = headerNames.map((name, i) => {
    const isFormulaColumn = !!headerFormulas[i] || name.toString()[0] === "|"
    const value = data[name]
    return isFormulaColumn || value === undefined || value === "" ? null : value
  })

  destSheet.appendRow(rowValues)
  const newRowPosition = destSheet.getLastRow()
  const appendedId = destSheet.getRange(newRowPosition, idColumn).getValue()
  if (String(appendedId) !== String(trip["Trip ID"])) {
    throw new Error(
      `Couldn't confirm trip ${trip["Trip ID"]} on ${destSheet.getName()} ` +
      `(row ${newRowPosition} has "${appendedId}"); the original was left in place.`
    )
  }

  try {
    safelyDeleteRow(sourceSheet, trip)
  } catch(e) {
    try {
      safelyDeleteRow(destSheet, {_rowPosition: newRowPosition})
    } catch(rollbackError) {
      logError(rollbackError)
      console.error(`Trip ${trip["Trip ID"]} is now on both ${sourceSheet.getName()} and ${destSheet.getName()}.`)
    }
    throw e
  }

  // appendRow() doesn't carry formatting across. The move has already
  // succeeded, so a formatting failure is logged rather than reported.
  try {
    applySheetFormatsAndValidation(destSheet, newRowPosition)
  } catch(e) { logError(e) }
}

/**
 * Writes field values to a trip's row by column name. Unlike
 * `setValuesByHeaderNames()`, a failure throws instead of being swallowed.
 * @param {GoogleAppsScript.Spreadsheet.Range} tripRow - Full-row range of the trip.
 * @param {Object} fields - Values keyed by column name; `null` clears the cell.
 */
function nkaddSetTripFields(tripRow, fields) {
  const sheet = tripRow.getSheet()
  const headerNames = getSheetHeaderNames(sheet, {forceRefresh: true}) || []
  Object.keys(fields).forEach(name => {
    const column = headerNames.indexOf(name) + 1
    if (!column) throw new Error(`${sheet.getName()} has no "${name}" column.`)
    sheet.getRange(tripRow.getRow(), column).setValue(fields[name] === null ? "" : fields[name])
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
function nkaddClaimTrip(tripId, agency, agencyNotes) {
  return nkaddRunTripAction("claiming that trip", () => {
    const found = nkaddFindTrip("Trips", tripId)
    if (!found) {
      return {ok: false, message: "That trip is no longer on the Trips sheet. Another agency may have claimed it."}
    }
    if (!nkaddIsOfferedTo(found.trip, agency) && !nkaddIsOpenTo(found.trip, agency)) {
      return {ok: false, message: "That trip is no longer available to you. Refresh to see the latest trips."}
    }
    nkaddMoveToClaimed(found.tripRow, agency, agencyNotes)
    log("NKADD trip claimed", `${tripId} claimed by ${agency}`)
    return {ok: true, message: `Claimed. The trip is now on the ${nkaddClaimedSheetName} sheet.`}
  })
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
function nkaddDeclineTrip(tripId, agency, reason) {
  return nkaddRunTripAction("declining that trip", () => {
    const found = nkaddFindTrip("Trips", tripId)
    if (!found) {
      return {ok: false, message: "That trip is no longer on the Trips sheet. Another agency may have claimed it."}
    }
    const trip = found.trip
    if (!nkaddIsOfferedTo(trip, agency) && !nkaddIsOpenTo(trip, agency)) {
      return {ok: false, message: "That trip is no longer available to you. Refresh to see the latest trips."}
    }
    const keepsStatus = trip["Status"] === nkaddStatusNeedsAgency
    let valuesToChange = {
      "Status": keepsStatus ? nkaddStatusNeedsAgency : nkaddStatusDeclined,
      "Agency": null,
      "Declined By": nkaddAddToDeclinedBy(trip["Declined By"], agency),
    }
    if (reason) {
      valuesToChange["Notes"] = [trip["Notes"], `${agency} declined: ${reason}`].filter(Boolean).join(" | ")
    }
    nkaddSetTripFields(found.tripRow, valuesToChange)
    log("NKADD trip declined", `${tripId} declined by ${agency}`)
    return {ok: true, message: "Declined. NKADD can now offer this trip to another agency."}
  })
}

/**
 * Gives a claimed trip back to the pool, moving it from Claimed Trips to Trips.
 * Only the agency holding the trip can return it.
 * @param {string} tripId - The `"Trip ID"` of the trip to return.
 * @param {string} agency - The agency giving the trip back.
 * @returns {{ok: boolean, message: string}} Result suitable for display in the dialog.
 */
function nkaddReturnTrip(tripId, agency) {
  return nkaddRunTripAction("returning that trip", () => {
    const found = nkaddFindTrip(nkaddClaimedSheetName, tripId)
    if (!found) {
      return {ok: false, message: `That trip is no longer on the ${nkaddClaimedSheetName} sheet.`}
    }
    if (found.trip["Agency"] !== agency) {
      return {ok: false, message: "That trip is held by another agency. Refresh to see the latest trips."}
    }
    nkaddMoveToTrips(found.tripRow, agency)
    log("NKADD trip returned", `${tripId} returned by ${agency}`)
    return {ok: true, message: "Returned. NKADD will offer this trip to another agency."}
  })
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
function nkaddReportResults(tripId, agency, results) {
  if (!results || !results["Trip Result"]) {
    return {ok: false, message: "Choose a trip result first."}
  }
  return nkaddRunTripAction("recording those results", () => {
    const found = nkaddFindTrip(nkaddClaimedSheetName, tripId)
    if (!found) {
      return {ok: false, message: `That trip is no longer on the ${nkaddClaimedSheetName} sheet.`}
    }
    if (found.trip["Agency"] !== agency) {
      return {ok: false, message: "That trip is held by another agency. Refresh to see the latest trips."}
    }
    nkaddMoveToArchive(found.tripRow, results)
    log("NKADD trip results reported", `${tripId}: ${results["Trip Result"]}`)
    return {ok: true, message: "Results recorded. The trip moved to Trip Archive."}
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
        nkaddSetTripFields(sheet.getRange(trip._rowPosition, 1), {"Status": nkaddStatusOffered, "Agency": agency})
      })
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
  if (!lock.tryLock(nkaddLockTimeoutMs)) {
    const error = new Error(nkaddBusyMessage)
    error.busy = true
    throw error
  }
  try {
    return action()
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
 * @param {function(): {ok: boolean, message: string}} action - The work to do.
 * @returns {{ok: boolean, message: string}}
 */
function nkaddRunTripAction(description, action) {
  try {
    return nkaddWithLock(action)
  } catch(e) {
    if (e.busy) return {ok: false, message: e.message}
    logError(e)
    return {
      ok: false,
      message: `Something went wrong ${description}. Refresh to check where the trip is now. ` +
        "If this keeps happening, let NKADD know.",
    }
  }
}

/**
 * Finds a trip on a sheet by its `"Trip ID"`.
 * @param {string} sheetName - The sheet to search.
 * @param {string} tripId - The Trip ID to look for.
 * @returns {{tripRow: GoogleAppsScript.Spreadsheet.Range, trip: Object}|null}
 *   The trip's full-row range and its row object, or `null` if it isn't there.
 * @throws {Error} When the sheet is missing or can't be read.
 */
function nkaddFindTrip(sheetName, tripId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName)
  if (!sheet) throw new Error(`The "${sheetName}" sheet is missing.`)
  if (!tripId) return null
  const trips = getRangeValuesAsTable(sheet.getDataRange(), {includeFormulaValues: false})
  if (!trips) throw new Error(`Couldn't read the "${sheetName}" sheet.`)
  const trip = trips.find(row => row["Trip ID"] === tripId)
  if (!trip) return null
  return {tripRow: getFullRow(sheet.getRange(trip._rowPosition, 1)), trip: trip}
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
 * Returns the participating agency list from the Lookups sheet, falling back to
 * `nkaddAgencies` (constants_local.js) if the lookup column is missing or empty.
 * @returns {string[]}
 */
function nkaddGetAgencies() {
  return nkaddGetLookupValues("lookupAgencies", nkaddAgencies)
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
