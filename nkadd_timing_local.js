/**
 * @fileoverview Times the trip board's server work, step by step.
 *
 * Each board load and action writes one line to the Apps Script Executions log:
 *
 *   [timing] Accept trip: 5210 ms = Find trip 900 + Add row 650 + … + other 120
 *
 * Only step names and times are logged, never trip or user details.
 *
 * Google holds writes back and applies them at the next read, so in these lines
 * the cost of a write, and of the recalculation it causes, can land on a later
 * step. `nkaddMeasure()` applies the writes inside each step instead, which
 * gives a truer breakdown; the timing report in the testing spreadsheet uses it.
 */

/**
 * The action being timed, or `null`. Each run of the script has its own.
 * @type {{steps: Object<string, number>, settleWrites: boolean}|null}
 */
let nkaddTimer = null

/**
 * Runs an action and returns how long it and each step inside it took.
 * @param {Function} action - The work to time.
 * @param {{settleWrites: boolean}} [options] - Whether to apply pending writes
 *   within each step. Slightly slower overall, but the steps are accurate.
 * @returns {{result: *, error: Error|undefined, totalMs: number, steps: Object<string, number>}}
 */
function nkaddMeasure(action, {settleWrites = false} = {}) {
  const timer = {steps: {}, settleWrites: settleWrites}
  const started = Date.now()
  const measured = {}
  nkaddTimer = timer
  try {
    measured.result = action()
    if (settleWrites) SpreadsheetApp.flush()
  } catch(e) {
    measured.error = e
  } finally {
    nkaddTimer = null
  }
  measured.totalMs = Date.now() - started
  const inSteps = Object.values(timer.steps).reduce((sum, ms) => sum + ms, 0)
  measured.steps = {...timer.steps, "other": Math.max(0, measured.totalMs - inSteps)}
  return measured
}

/**
 * Runs an action, logs how long it took, and returns its result. Inside another
 * timed action this just runs it, so its steps count toward the outer one.
 * @param {string} name - What to call the action in the log.
 * @param {Function} action - The work to time.
 * @returns {*} Whatever `action` returns.
 */
function nkaddTimeAction(name, action) {
  if (nkaddTimer) return action()
  const measured = nkaddMeasure(action)
  const steps = Object.keys(measured.steps).map(step => `${step} ${measured.steps[step]}`).join(" + ")
  console.log(`[timing] ${name}: ${measured.totalMs} ms = ${steps}`)
  if (measured.error) throw measured.error
  return measured.result
}

/**
 * Runs one step and adds its time to the action being timed, if there is one.
 * A step that repeats, as in a bulk action, is added up. Steps must not nest, or
 * their time would be counted twice.
 * @param {string} step - What to call the step.
 * @param {Function} work - The step's work.
 * @returns {*} Whatever `work` returns.
 */
function nkaddTimeStep(step, work) {
  const timer = nkaddTimer
  if (!timer) return work()
  const started = Date.now()
  try {
    const result = work()
    if (timer.settleWrites) SpreadsheetApp.flush()
    return result
  } finally {
    timer.steps[step] = (timer.steps[step] || 0) + Date.now() - started
  }
}
