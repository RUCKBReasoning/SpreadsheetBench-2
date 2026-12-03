// @requires: core, ets_engine
// @excel: FORECAST.ETS
// @source: excel-fitted

/**
 * Excel FORECAST.ETS(target_date, values, timeline, [seasonality], [data_completion],
 * [aggregation]): the AAA exponential-smoothing forecast at target_date.
 *
 * Matches desktop Excel for trend-only series (seasonality 0, or none detected); seasonal
 * series follow the best model found so far (library/tests/ets_findings.md).
 *
 * @param {any} target_date
 * @param {any} values
 * @param {any} timeline
 * @param {any} seasonality
 * @param {any} data_completion
 * @param {any} aggregation
 * @return The forecast
 * @customfunction
 */
function FORECAST_ETS(target_date, values, timeline, seasonality, data_completion, aggregation) {
  var fit = etsFit_(values, timeline, seasonality, data_completion, aggregation);
  return lift_(target_date, function (t) { return etsForecast_(fit, num_(t, "target_date")); });
}
