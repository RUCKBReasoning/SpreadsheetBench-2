// @feature: datatables
// @source: microsoft-docs, excel-fitted

// Excel what-if Data Tables ({=TABLE(r1, r2)}) recomputed the way Excel does it: for each
// result cell, put the header values into the input cells, recalculate, read the model
// formula, then put the inputs back. Google's import keeps only Excel's cached values, so
// without this the table never updates.
//
// Header cells can be formulas that depend on the input cells. Excel then resolves each
// header list on its own before computing the grid: it walks the list in order, starting
// from the original input value, and each header is evaluated with the input set to the
// value just substituted (the other input stays at its original value). Checked against
// desktop Excel in library/tests/datatable_order_oracle.py; with constant headers this is
// just the header values.
//
// Runs from the "Excel" menu, and from a simple onEdit trigger within its 30-second limit.
// Script writes don't fire onEdit, so recalculating can't trigger itself. The table
// definitions are filled in by the converter (convert/datatables.py).

var XL_DATA_TABLES_ = []; // replaced per workbook by the converter
var XL_DT_PENDING_ = "xl_data_tables_pending_inputs";
var XL_DT_BUDGET_MS_ = 25000;

// Error values can't be written as values, so write formulas that produce them.
var XL_DT_ERRORS_ = { "#DIV/0!": "=1/0", "#N/A": "=NA()", "#NUM!": "=SQRT(-1)", "#REF!": "=#REF!",
  "#VALUE!": "=VALUE(\"x\")", "#NULL!": "=ERROR.TYPE(1)/0", "#NAME?": "=XL_NO_SUCH_FUNCTION()" };

function onOpen() {
  if (!XL_DATA_TABLES_.length) return;
  SpreadsheetApp.getUi().createMenu("Excel")
    .addItem("Recalculate data tables", "XL_DATA_TABLES_RECALCULATE")
    .addItem("Restore data-table inputs", "XL_DATA_TABLES_RESTORE_INPUTS")
    .addToUi();
}

function onEdit(e) {
  if (!XL_DATA_TABLES_.length || !e || !e.range) return;
  var sheet = e.range.getSheet().getName();
  for (var i = 0; i < XL_DATA_TABLES_.length; i++) {
    var t = XL_DATA_TABLES_[i];
    if (t.sheet === sheet && xlDtOverlaps_(e.range, e.range.getSheet().getRange(t.ref))) return; // editing a result cell
  }
  xlDtRecalculate_(XL_DT_BUDGET_MS_);
}

/** Menu: recalculate every table (no time budget beyond Apps Script's own). */
function XL_DATA_TABLES_RECALCULATE() {
  var done = xlDtRecalculate_(0);
  SpreadsheetApp.getActive().toast(done + " of " + XL_DATA_TABLES_.length + " data tables recalculated", "Excel");
}

/** Menu: put the input cells back if a recalculation was interrupted. */
function XL_DATA_TABLES_RESTORE_INPUTS() {
  var props = PropertiesService.getDocumentProperties(), saved = props.getProperty(XL_DT_PENDING_);
  if (saved) xlDtRestore_(SpreadsheetApp.getActive(), JSON.parse(saved));
  props.deleteProperty(XL_DT_PENDING_);
  SpreadsheetApp.getActive().toast(saved ? "Inputs restored" : "Nothing to restore", "Excel");
}

/** Recalculate tables until done or budgetMs runs out (0 = no budget); returns how many finished. */
function xlDtRecalculate_(budgetMs) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) return 0;
  var ss = SpreadsheetApp.getActive(), started = Date.now(), done = 0;
  try {
    for (var i = 0; i < XL_DATA_TABLES_.length; i++) {
      var t = XL_DATA_TABLES_[i], sheet = ss.getSheetByName(t.sheet);
      if (!sheet) continue;
      if (budgetMs && Date.now() - started > budgetMs) { xlDtMarkStale_(sheet, t, true); continue; }
      sheet.getRange(t.ref).setValues(xlDtCompute_(ss, sheet, t));
      xlDtMarkStale_(sheet, t, false);
      done++;
    }
  } finally {
    lock.releaseLock();
  }
  return done;
}

/** Excel's procedure for one table; returns the result block as values (errors as formulas). */
function xlDtCompute_(ss, sheet, t) {
  var out = sheet.getRange(t.ref), rows = out.getNumRows(), cols = out.getNumColumns();
  if (t.deleted_input) return xlDtFill_(rows, cols, XL_DT_ERRORS_["#REF!"]);
  var inputs = t.kind === "2d" ? [t.row_input, t.col_input] : [t.input];
  var saved = inputs.map(function (a1) { return xlDtSnapshot_(sheet, a1); });
  PropertiesService.getDocumentProperties().setProperty(XL_DT_PENDING_, JSON.stringify(saved));
  var res = [];
  try {
    if (t.kind === "2d") {
      var rowVals = xlDtResolve_(sheet, t.row_input, t.row_values);
      xlDtRestore_(ss, [saved[0]]);
      var colVals = xlDtResolve_(sheet, t.col_input, t.col_values);
      xlDtRestore_(ss, [saved[1]]);
      var corner = sheet.getRange(t.corner);
      for (var r = 0; r < rows; r++) {
        res.push([]);
        for (var c = 0; c < cols; c++) {
          sheet.getRange(t.row_input).setValue(rowVals[c]);
          sheet.getRange(t.col_input).setValue(colVals[r]);
          SpreadsheetApp.flush();
          res[r].push(xlDtOut_(corner.getDisplayValue(), corner.getValue()));
        }
      }
    } else if (t.kind === "column") {
      var vals = xlDtResolve_(sheet, t.input, t.values), f = sheet.getRange(t.formulas);
      xlDtRestore_(ss, saved);
      for (var i = 0; i < rows; i++) {
        sheet.getRange(t.input).setValue(vals[i]);
        SpreadsheetApp.flush();
        var shown = f.getDisplayValues()[0], got = f.getValues()[0];
        res.push(got.map(function (v, k) { return xlDtOut_(shown[k], v); }));
      }
    } else {
      var hv = xlDtResolve_(sheet, t.input, t.values), g = sheet.getRange(t.formulas);
      xlDtRestore_(ss, saved);
      for (var r2 = 0; r2 < rows; r2++) res.push([]);
      for (var j = 0; j < cols; j++) {
        sheet.getRange(t.input).setValue(hv[j]);
        SpreadsheetApp.flush();
        var shownCol = g.getDisplayValues(), gotCol = g.getValues();
        for (var k = 0; k < rows; k++) res[k].push(xlDtOut_(shownCol[k][0], gotCol[k][0]));
      }
    }
  } finally {
    xlDtRestore_(ss, saved);
    PropertiesService.getDocumentProperties().deleteProperty(XL_DT_PENDING_);
    SpreadsheetApp.flush();
  }
  return res;
}

/**
 * The values Excel substitutes for one header list, flattened. With formula headers, walk
 * the list: each header is read after the input holds the previous substituted value.
 */
function xlDtResolve_(sheet, inputA1, valuesA1) {
  var range = sheet.getRange(valuesA1), flat = [].concat.apply([], range.getValues());
  var live = [].concat.apply([], range.getFormulas()).some(function (f) { return !!f; });
  if (!live) return flat;
  var input = sheet.getRange(inputA1), out = [];
  for (var k = 0; k < flat.length; k++) {
    SpreadsheetApp.flush();
    var v = [].concat.apply([], range.getValues())[k];
    input.setValue(v);
    out.push(v);
  }
  return out;
}

/** An input cell's content, so it can be put back exactly (a formula stays a formula). */
function xlDtSnapshot_(sheet, a1) {
  var r = sheet.getRange(a1);
  return { sheet: sheet.getName(), a1: a1, formula: r.getFormula(), value: r.getValue() };
}

function xlDtRestore_(ss, saved) {
  for (var i = saved.length - 1; i >= 0; i--) { // reverse order: the same cell may appear twice
    var s = saved[i], r = ss.getSheetByName(s.sheet).getRange(s.a1);
    if (s.formula) r.setFormula(s.formula); else r.setValue(s.value);
  }
}

/** A computed cell for setValues: errors become formulas that produce the same error. */
function xlDtOut_(display, value) {
  if (typeof display === "string" && XL_DT_ERRORS_[display]) return XL_DT_ERRORS_[display];
  return value;
}

function xlDtFill_(rows, cols, v) {
  var out = [];
  for (var r = 0; r < rows; r++) { out.push([]); for (var c = 0; c < cols; c++) out[r].push(v); }
  return out;
}

function xlDtMarkStale_(sheet, t, stale) {
  sheet.getRange(t.ref).getCell(1, 1).setNote(stale ? "Data table out of date: use Excel > Recalculate data tables." : "");
}

function xlDtOverlaps_(a, b) {
  return a.getRow() <= b.getLastRow() && b.getRow() <= a.getLastRow() &&
    a.getColumn() <= b.getLastColumn() && b.getColumn() <= a.getLastColumn();
}
