// @requires: core, ets_engine
// @excel: FORECAST.ETS.STAT
// @source: excel-fitted

/**
 * Excel FORECAST.ETS.STAT(values, timeline, statistic_type, [seasonality], [data_completion],
 * [aggregation]): a statistic of the fitted model. 1 alpha, 2 beta, 3 gamma, 4 MASE,
 * 5 SMAPE, 6 MAE, 7 RMSE, 8 the timeline step.
 *
 * @param {any} values
 * @param {any} timeline
 * @param {any} statistic_type
 * @param {any} seasonality
 * @param {any} data_completion
 * @param {any} aggregation
 * @return The statistic
 * @customfunction
 */
function FORECAST_ETS_STAT(values, timeline, statistic_type, seasonality, data_completion, aggregation) {
  var k = int_(statistic_type, "statistic_type");
  if (k < 1 || k > 8) xlErr_("#NUM!", "statistic_type must be 1-8");
  return etsStat_(etsFit_(values, timeline, seasonality, data_completion, aggregation), k);
}
