/**
 * @fileoverview Tests and timings that run inside a real spreadsheet.
 *
 * For the testing and demo spreadsheets only: `scripts/clasp-env.sh` leaves this
 * file out of production, so no other file may depend on anything in it.
 *
 * The tests in `tests/` run against an imitation of Google Sheets. These check
 * what an imitation can't prove: that Sheets keeps formula-like text as text,
 * that rows really append and delete, that the lock works, and that setup left
 * the sheets as the code expects.
 *
 * Each run adds its own trips, with IDs starting with `nkaddTestIdPrefix`, and
 * removes them and their Trip Activity rows at the end. No other row is changed.
 * Actions are called directly, so a script never passes through the browser or
 * a genuine edit; docs/release-checklist.md covers those by hand.
 */

/** @type {string} Start of the Trip ID of every trip these tests create. */
const nkaddTestIdPrefix = "NKADD-TEST-"

/**
 * Runs the tests and shows the results. Exposed on the "NKADD Coordination"
 * menu (see `build_local.js`).
 */
function nkaddRunIntegrationTests() {
  try {
    const ui = safeGetUi()
    const name = SpreadsheetApp.getActiveSpreadsheet().getName()
    if (ui) {
      const response = ui.alert(
        "Run coordination tests",
        `This adds a few test trips to "${name}", moves them between sheets, and removes them again. ` +
          "It takes a minute or two. Please don't edit the spreadsheet while it runs.\n\nContinue?",
        ui.ButtonSet.YES_NO
      )
      if (response !== ui.Button.YES) return
    }
    const results = nkaddIntegrationChecks_()
    const failed = results.filter(result => !result.ok)
    const summary = `${results.length - failed.length} of ${results.length} checks passed.`
    const report = results.map(r => `${r.ok ? "PASS" : "FAIL"}  ${r.name}${r.ok ? "" : `\n          ${r.message}`}`).join("\n")
    console.log(`${summary}\n${report}`)
    if (ui) ui.alert(failed.length ? "Some coordination tests failed" : "Coordination tests passed", `${summary}\n\n${report}`, ui.ButtonSet.OK)
  } catch(e) {
    logError(e)
    SpreadsheetApp.getActiveSpreadsheet().toast(`The tests stopped early: ${e.message}`, "Coordination tests", 15)
  }
}

/**
 * Runs every check and cleans up, whether or not they pass.
 * @returns {{name: string, ok: boolean, message: string}[]} One result per check.
 */
function nkaddIntegrationChecks_() {
  const results = []
  const check = (name, body) => {
    try {
      body()
      results.push({name: name, ok: true, message: ""})
    } catch(e) {
      results.push({name: name, ok: false, message: e.message})
    }
  }
  const agency = nkaddGetAgencies()[0]
  const claimed = nkaddClaimedSheetName

  nkaddRemoveTestRows_()   // left over from a run that was cut short
  try {
    check("Setup has been run: sheets, columns and repair metadata", () => {
      const missing = []
      const expected = {
        "Trips": Object.keys(localColumns["Trips"]),
        "Trip Archive": Object.keys(localColumns["Trip Archive"]),
        [claimed]: Object.keys(getConfiguredColumns()[claimed]),
        [nkaddActivitySheetName]: Object.keys(getConfiguredColumns()[nkaddActivitySheetName]),
      }
      const ss = SpreadsheetApp.getActiveSpreadsheet()
      const registered = ss.createDeveloperMetadataFinder().withKey("sheetName").find().map(md => md.getValue())
      Object.keys(expected).forEach(sheetName => {
        const sheet = ss.getSheetByName(sheetName)
        if (!sheet) return missing.push(`the ${sheetName} sheet`)
        const headerNames = getSheetHeaderNames(sheet, {forceRefresh: true})
        expected[sheetName].filter(name => !headerNames.includes(name))
          .forEach(name => missing.push(`${sheetName}: ${name}`))
        if (!registered.includes(sheetName)) missing.push(`repair metadata for ${sheetName}`)
      })
      nkaddExpect_(!missing.length, `Run "Set up coordination sheets". Missing: ${missing.join("; ")}`)
    })

    check("Google says who is signed in", () => {
      nkaddExpect_(nkaddGetActiveEmail(), "Session.getActiveUser() gave no email.")
    })

    check("Claim: the trip moves, and formula-like text stays text", () => {
      const id = nkaddAddTestTrip_("Trips", {"Status": nkaddStatusOffered, "Agency": agency, "Notes": "'=1+1"})
      nkaddExpectOk_(nkaddClaimTrip_(id, agency, "=SUM(1,1)"))
      nkaddExpectOnlyOn_(id, claimed)
      nkaddExpectText_(id, claimed, "Notes", "=1+1")
      nkaddExpectText_(id, claimed, "Agency Notes", "=SUM(1,1)")
      nkaddExpect_(isValidDate(nkaddTestCell_(id, claimed, "Claim TS").getValue()), "Claim TS isn't a date.")
    })

    check("A moved trip keeps its formats and dropdown rules", () => {
      const fields = {"Status": nkaddStatusOffered, "Agency": agency}
      // Two, so the second is sure to have a row above it to copy from.
      const tripIds = [nkaddAddTestTrip_("Trips", fields), nkaddAddTestTrip_("Trips", fields)]
      tripIds.forEach(id => nkaddExpectOk_(nkaddClaimTrip_(id, agency)))
      const shown = nkaddTestCell_(tripIds[1], claimed, "Claim TS").getDisplayValue()
      nkaddExpect_(/^\d+\/\d+\/\d{4} \d+:\d\d [ap]m$/i.test(shown), `Claim TS shows as "${shown}".`)
      nkaddExpect_(nkaddTestCell_(tripIds[1], claimed, "Status").getDataValidation(), "Status has no dropdown.")
    })

    check("Decline: the reason is added to Notes as text", () => {
      const id = nkaddAddTestTrip_("Trips", {"Status": nkaddStatusOffered, "Agency": agency, "Notes": "'=1+1"})
      nkaddExpectOk_(nkaddDeclineTrip_(id, agency, "no van"))
      nkaddExpectOnlyOn_(id, "Trips")
      nkaddExpectText_(id, "Trips", "Status", nkaddStatusDeclined)
      nkaddExpectText_(id, "Trips", "Declined By", agency)
      nkaddExpectText_(id, "Trips", "Notes", `=1+1 | ${agency} declined: no van`)
    })

    check("Return: the trip goes back to Trips as Needs Agency", () => {
      const id = nkaddAddTestTrip_(claimed, {"Status": nkaddStatusClaimed, "Agency": agency})
      nkaddExpectOk_(nkaddReturnTrip_(id, agency))
      nkaddExpectOnlyOn_(id, "Trips")
      nkaddExpectText_(id, "Trips", "Status", nkaddStatusNeedsAgency)
    })

    check("Report results: the trip is archived as Closed", () => {
      const result = nkaddGetTripResults()[0]
      nkaddExpect_(result, "The Trip Results list on Lookups is empty.")
      const id = nkaddAddTestTrip_(claimed, {"Status": nkaddStatusClaimed, "Agency": agency})
      nkaddExpectOk_(nkaddReportResults_(id, agency, {"Trip Result": result}))
      nkaddExpectOnlyOn_(id, "Trip Archive")
      nkaddExpectText_(id, "Trip Archive", "Trip Result", result)
      nkaddExpectText_(id, "Trip Archive", "Status", nkaddStatusClosed)
    })

    check("Bulk claim: one bad trip doesn't stop the others", () => {
      const fields = {"Status": nkaddStatusOffered, "Agency": agency}
      // The second isn't selected, so the rows to delete aren't all together.
      const [first, unselected, third, fourth] = [1, 2, 3, 4].map(() => nkaddAddTestTrip_("Trips", fields))
      const result = nkaddClaimTrips_([first, `${nkaddTestIdPrefix}missing`, third, fourth], agency)
      nkaddExpect_(!result.ok && result.message.startsWith("3 trips claimed"), result.message)
      ;[first, third, fourth].forEach(id => nkaddExpectOnlyOn_(id, claimed))
      nkaddExpectOnlyOn_(unselected, "Trips")
      nkaddExpectText_(fourth, nkaddActivitySheetName, "Action", "Claimed")
      nkaddExpect_(nkaddTestCell_(fourth, claimed, "Status").getDataValidation(), "Status has no dropdown.")
    })

    check("Bulk decline: every trip is updated", () => {
      const fields = {"Status": nkaddStatusOffered, "Agency": agency}
      const tripIds = [nkaddAddTestTrip_("Trips", fields), nkaddAddTestTrip_("Trips", fields)]
      nkaddExpectOk_(nkaddDeclineTrips_(tripIds, agency, "full"))
      tripIds.forEach(id => {
        nkaddExpectText_(id, "Trips", "Status", nkaddStatusDeclined)
        nkaddExpectText_(id, "Trips", "Notes", `${agency} declined: full`)
      })
    })

    check("A Trip ID used twice is refused", () => {
      const fields = {"Status": nkaddStatusOffered, "Agency": agency}
      const id = nkaddAddTestTrip_("Trips", fields)
      nkaddAddTestTrip_("Trips", {...fields, "Trip ID": id})
      const result = nkaddClaimTrip_(id, agency)
      nkaddExpect_(!result.ok && result.message.includes("share the Trip ID"), result.message)
    })

    check("Status set to Claimed in the sheet moves the trip", () => {
      const id = nkaddAddTestTrip_("Trips", {"Status": nkaddStatusOffered, "Agency": agency})
      const cell = nkaddTestCell_(id, "Trips", "Status")
      cell.setValue(nkaddStatusClaimed)
      nkaddStatusEditTrigger(cell)
      nkaddExpectOnlyOn_(id, claimed)
    })

    check("Trip Activity records the action and the user", () => {
      const id = nkaddAddTestTrip_("Trips", {"Status": nkaddStatusOffered, "Agency": agency})
      nkaddExpectOk_(nkaddClaimTrip_(id, agency))
      nkaddExpectText_(id, nkaddActivitySheetName, "Action", "Claimed")
      nkaddExpectText_(id, nkaddActivitySheetName, "User", nkaddGetActiveEmail() || "Unknown")
      nkaddExpect_(isValidDate(nkaddTestCell_(id, nkaddActivitySheetName, "When").getValue()), "When isn't a date.")
    })
  } finally {
    check("The test rows were removed", () => {
      nkaddRemoveTestRows_()
      const left = nkaddTestSheetNames_().filter(name => nkaddTestRows_(name, nkaddTestIdPrefix).length)
      nkaddExpect_(!left.length, `Delete rows whose Trip ID starts with ${nkaddTestIdPrefix} on: ${left.join(", ")}`)
    })
  }
  return results
}

/**
 * Throws unless `condition` is truthy.
 * @param {*} condition - What should be true.
 * @param {string} message - What to report when it isn't.
 */
function nkaddExpect_(condition, message) {
  if (!condition) throw new Error(message)
}

/**
 * Throws unless a trip action succeeded.
 * @param {{ok: boolean, message: string}} result - What the action returned.
 */
function nkaddExpectOk_(result) {
  nkaddExpect_(result.ok, `The action was refused: ${result.message}`)
}

/**
 * Throws unless the trip has exactly one row, on the given sheet.
 * @param {string} tripId - The trip to look for.
 * @param {string} sheetName - The one trip sheet it should be on.
 */
function nkaddExpectOnlyOn_(tripId, sheetName) {
  const found = ["Trips", nkaddClaimedSheetName, "Trip Archive"]
    .flatMap(name => nkaddTestRows_(name, tripId).map(() => name))
  nkaddExpect_(found.length === 1 && found[0] === sheetName,
    `Expected the trip on ${sheetName} only, but found it on: ${found.join(", ") || "no sheet"}.`)
}

/**
 * Throws unless a cell holds exactly this text and isn't a formula.
 * @param {string} tripId - The row's Trip ID.
 * @param {string} sheetName - The sheet to look on.
 * @param {string} columnName - The column to check.
 * @param {string} expected - The text it should hold.
 */
function nkaddExpectText_(tripId, sheetName, columnName, expected) {
  const cell = nkaddTestCell_(tripId, sheetName, columnName)
  nkaddExpect_(!cell.getFormula(), `${columnName} became a formula: ${cell.getFormula()}`)
  nkaddExpect_(cell.getValue() === expected, `${columnName} is "${cell.getValue()}", not "${expected}".`)
}

/**
 * Adds a test trip below the last row of a sheet.
 * @param {string} sheetName - The sheet to add it to.
 * @param {Object} fields - Column values beyond the ones every trip needs.
 * @returns {string} The new trip's ID.
 */
function nkaddAddTestTrip_(sheetName, fields) {
  return nkaddAddTestTrips_(sheetName, fields, 1)[0]
}

/**
 * Adds several test trips in one write.
 * @param {string} sheetName - The sheet to add them to.
 * @param {Object} fields - Column values beyond the ones every trip needs.
 * @param {number} count - How many to add.
 * @returns {string[]} The new trips' IDs, top to bottom.
 */
function nkaddAddTestTrips_(sheetName, fields, count) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName)
  const shared = {"Trip Date": dateAdd(dateToday(), 1), "Customer Name and ID": nkaddTestCustomer_()}
  const trips = Array.from({length: count}, () =>
    ({"Trip ID": nkaddTestIdPrefix + Utilities.getUuid(), ...shared, ...fields}))
  const headerNames = getSheetHeaderNames(sheet, {forceRefresh: true})
  const firstRow = nkaddAppendRows(sheet, trips.map(trip =>
    headerNames.map(name => trip[name] === undefined ? null : trip[name])))
  nkaddFormatNewRows(sheet, firstRow, count)
  SpreadsheetApp.flush()
  return trips.map(trip => trip["Trip ID"])
}

/**
 * Finds a customer already in the spreadsheet, because the trip sheets only
 * accept names from the Customers sheet.
 * @returns {string} A `"Customer Name and ID"` value.
 */
function nkaddTestCustomer_() {
  const columnName = "Customer Name and ID"
  for (const sheetName of ["Customers", "Trips", nkaddClaimedSheetName, "Trip Archive"]) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName)
    const row = sheet && getRangeValuesAsTable(sheet.getDataRange()).find(values => values[columnName])
    if (row) return row[columnName]
  }
  throw new Error("Add a customer to the Customers sheet first, so the test trips have a rider.")
}

/**
 * The cell in one column of a test row.
 * @param {string} tripId - The row's Trip ID.
 * @param {string} sheetName - The sheet to look on.
 * @param {string} columnName - The column wanted.
 * @returns {GoogleAppsScript.Spreadsheet.Range}
 */
function nkaddTestCell_(tripId, sheetName, columnName) {
  SpreadsheetApp.flush()
  const rows = nkaddTestRows_(sheetName, tripId)
  nkaddExpect_(rows.length, `The trip has no row on ${sheetName}.`)
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName)
  const column = getSheetHeaderNames(sheet, {forceRefresh: true}).indexOf(columnName) + 1
  nkaddExpect_(column, `${sheetName} has no "${columnName}" column.`)
  return sheet.getRange(rows[0], column)
}

/**
 * Finds rows by the start of their Trip ID.
 * @param {string} sheetName - The sheet to search.
 * @param {string} idStart - A whole Trip ID, or the test prefix.
 * @returns {number[]} Row positions, top to bottom.
 */
function nkaddTestRows_(sheetName, idStart) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName)
  if (!sheet) return []
  const column = getSheetHeaderNames(sheet, {forceRefresh: true}).indexOf("Trip ID") + 1
  if (!column) return []
  return sheet.getRange(1, column, sheet.getLastRow(), 1).getValues().flat()
    .map((id, i) => String(id).startsWith(idStart) ? i + 1 : 0)
    .filter(Boolean)
}

/** @returns {string[]} Every sheet the tests add rows to. */
function nkaddTestSheetNames_() {
  return ["Trips", nkaddClaimedSheetName, "Trip Archive", nkaddActivitySheetName]
}

/** Deletes every row whose Trip ID starts with the test prefix. */
function nkaddRemoveTestRows_() {
  nkaddWithLock(() => {
    nkaddTestSheetNames_().forEach(sheetName => {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName)
      nkaddDeleteRows(sheet, nkaddTestRows_(sheetName, nkaddTestIdPrefix))
    })
    SpreadsheetApp.flush()
  })
}

/** @type {number} Stop starting new timings after this long, well inside Google's 6-minute limit. */
const nkaddTimingBudgetMs = 200000

/**
 * Times board loads and each trip action on test trips, and shows where the
 * time went. Exposed on the "NKADD Coordination" menu (see `build_local.js`).
 */
function nkaddRunTimingReport() {
  try {
    const ui = safeGetUi()
    const name = SpreadsheetApp.getActiveSpreadsheet().getName()
    if (ui) {
      const response = ui.alert(
        "Time the trip board",
        `This adds test trips to "${name}", times each action on them, and removes them again. ` +
          "It can take 5 minutes. Please don't edit the spreadsheet while it runs.\n\nContinue?",
        ui.ButtonSet.YES_NO
      )
      if (response !== ui.Button.YES) return
    }
    const report = nkaddTimingReport_()
    console.log(report)
    if (ui) ui.alert("Trip board timings", report, ui.ButtonSet.OK)
  } catch(e) {
    logError(e)
    SpreadsheetApp.getActiveSpreadsheet().toast(`The timings stopped early: ${e.message}`, "Trip board timings", 15)
  }
}

/**
 * Times each action and describes the results. Each timing does what the server
 * does for a click: check access, then act. Bulk actions use every other test
 * trip, because rows that aren't together are slower to delete.
 * @returns {string} The report, as plain text.
 */
function nkaddTimingReport_() {
  const started = Date.now()
  const agency = nkaddGetAgencies()[0]
  const result = nkaddGetTripResults()[0]
  const offered = {"Status": nkaddStatusOffered, "Agency": agency}
  const held = {"Status": nkaddStatusClaimed, "Agency": agency}
  const scenarios = [
    {name: "Load board", times: 3, trips: 0},
    {name: "Accept one trip", times: 3, trips: 1, sheet: "Trips", fields: offered,
      act: ids => nkaddClaimTrip_(ids[0], agency)},
    {name: "Decline one trip", times: 2, trips: 1, sheet: "Trips", fields: offered,
      act: ids => nkaddDeclineTrip_(ids[0], agency, "timing")},
    {name: "Report one result", times: 2, trips: 1, sheet: nkaddClaimedSheetName, fields: held,
      act: ids => nkaddReportResults_(ids[0], agency, {"Trip Result": result})},
    {name: "Accept 10 selected", times: 1, trips: 10, sheet: "Trips", fields: offered,
      act: ids => nkaddClaimTrips_(ids, agency)},
    {name: `Accept ${nkaddMaxBulkTrips} selected`, times: 1, trips: nkaddMaxBulkTrips, sheet: "Trips", fields: offered,
      act: ids => nkaddClaimTrips_(ids, agency)},
  ]
  const ss = SpreadsheetApp.getActiveSpreadsheet()
  const lines = ["Rows: " + nkaddTestSheetNames_().concat("Runs")
    .map(name => [name, ss.getSheetByName(name)])
    .filter(([name, sheet]) => sheet)
    .map(([name, sheet]) => `${name} ${sheet.getLastRow() - 1}`).join(", ")]

  nkaddRemoveTestRows_()   // left over from a run that was cut short
  try {
    scenarios.forEach(scenario => {
      const runs = []
      for (let i = 0; i < scenario.times; i++) {
        if (Date.now() - started > nkaddTimingBudgetMs) break
        const ids = !scenario.trips ? []
          : nkaddAddTestTrips_(scenario.sheet, scenario.fields, scenario.trips * 2).filter((id, n) => n % 2 === 0)
        const measured = nkaddMeasure(() => {
          if (!scenario.act) {
            const board = nkaddReadBoard_(agency)
            nkaddExpect_(!board.error, board.error)
            return
          }
          nkaddTimeStep("Check access", nkaddGetUserAccess)
          nkaddExpectOk_(scenario.act(ids))
        }, {settleWrites: true})
        if (measured.error) {
          lines.push("", `${scenario.name}: failed. ${measured.error.message}`)
          return
        }
        runs.push(measured)
      }
      lines.push("", nkaddDescribeTimings_(scenario.name, runs))
    })
  } finally {
    nkaddRemoveTestRows_()
  }
  return lines.join("\n")
}

/**
 * Averages several timings of one action, slowest step first.
 * @param {string} name - The action.
 * @param {{totalMs: number, steps: Object<string, number>}[]} runs - Its timings.
 * @returns {string} One line for the total and one for the steps.
 */
function nkaddDescribeTimings_(name, runs) {
  if (!runs.length) return `${name}: not timed, to stay inside Google's time limit.`
  const seconds = ms => (ms / 1000).toFixed(1)
  const average = values => values.reduce((sum, value) => sum + value, 0) / runs.length
  const steps = [...new Set(runs.flatMap(run => Object.keys(run.steps)))]
    .map(step => ({step: step, ms: average(runs.map(run => run.steps[step] || 0))}))
    .filter(({ms}) => ms >= 50)
    .sort((a, b) => b.ms - a.ms)
  return `${name}: ${seconds(average(runs.map(run => run.totalMs)))} s ` +
    `(${runs.map(run => seconds(run.totalMs)).join(", ")})\n` +
    steps.map(({step, ms}) => `   ${step} ${seconds(ms)}`).join("\n")
}
