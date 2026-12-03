// @requires: core, ets_engine
// @excel: FORECAST.ETS.CONFINT
// @source: excel-fitted

/**
 * Excel FORECAST.ETS.CONFINT(target_date, values, timeline, [confidence_level], [seasonality],
 * [data_completion], [aggregation]): the radius of the confidence interval around
 * FORECAST.ETS at target_date (confidence 95% by default).
 *
 * @param {any} target_date
 * @param {any} values
 * @param {any} timeline
 * @param {any} confidence_level
 * @param {any} seasonality
 * @param {any} data_completion
 * @param {any} aggregation
 * @return The confidence radius
 * @customfunction
 */
function FORECAST_ETS_CONFINT(target_date, values, timeline, confidence_level, seasonality, data_completion, aggregation) {
  var level = omitted_(confidence_level) ? 0.95 : num_(confidence_level, "confidence_level");
  if (!(level > 0 && level < 1)) xlErr_("#NUM!", "confidence_level must be between 0 and 1");
  var fit = etsFit_(values, timeline, seasonality, data_completion, aggregation);
  return lift_(target_date, function (t) { return etsConfint_(fit, num_(t, "target_date"), level); });
}
