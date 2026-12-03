// @requires: core, ets_engine
// @excel: FORECAST.ETS.SEASONALITY
// @source: excel-fitted

/**
 * Excel FORECAST.ETS.SEASONALITY(values, timeline, [data_completion], [aggregation]): the
 * season length FORECAST.ETS detects, or 0 for none.
 *
 * @param {any} values
 * @param {any} timeline
 * @param {any} data_completion
 * @param {any} aggregation
 * @return The detected season length
 * @customfunction
 */
function FORECAST_ETS_SEASONALITY(values, timeline, data_completion, aggregation) {
  return etsDetect_(etsPrepare_(values, timeline, data_completion, aggregation).y, ETS_CONFIG_);
}
