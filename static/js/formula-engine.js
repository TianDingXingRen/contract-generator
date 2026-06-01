/**
 * formula-engine.js - 安全公式求值引擎
 * 与后端 field_eval.py 保持一致: + - * / () SUM/AVG/MAX/MIN/COUNT
 */
(function () {
  'use strict';

  function safeEval(expr, context) {
    if (!expr || !expr.trim()) return 0;
    expr = expr.trim();
    if (/[^0-9a-zA-Z_一-鿿+\-*/().,\s]/.test(expr)) return 0;

    var aggFuncs = {
      SUM: function (arr) { return arr.reduce(function (a, b) { return a + b; }, 0); },
      AVG: function (arr) { return arr.length ? arr.reduce(function (a, b) { return a + b; }, 0) / arr.length : 0; },
      MAX: function (arr) { return arr.length ? Math.max.apply(null, arr) : 0; },
      MIN: function (arr) { return arr.length ? Math.min.apply(null, arr) : 0; },
      COUNT: function (arr) { return arr.length; }
    };

    expr = expr.replace(/(SUM|AVG|MAX|MIN|COUNT)\(([^)]+)\)/g, function (match, func, args) {
      var vals = args.split(',').map(function (s) {
        s = s.trim();
        if (context.hasOwnProperty(s)) return parseFloat(context[s]) || 0;
        var num = parseFloat(s);
        return isNaN(num) ? 0 : num;
      });
      return aggFuncs[func](vals);
    });

    var resolved = expr;
    var contextKeys = Object.keys(context).sort(function (a, b) { return b.length - a.length; });
    contextKeys.forEach(function (key) {
      var escaped = key.replace(/[.*+?^${}()|[\]\]/g, '\$&');
      var re = new RegExp('\b' + escaped + '\b', 'g');
      var val = parseFloat(context[key]);
      resolved = resolved.replace(re, isNaN(val) ? 0 : val);
    });

    if (/[^0-9+\-*/().\s]/.test(resolved)) return 0;
    try {
      return Function('"use strict"; return (' + resolved + ')')();
    } catch (e) { return 0; }
  }

  function buildCalcContext(fieldDefs) {
    var context = {};
    fieldDefs.forEach(function (f) {
      var key = f.key;
      if (!key) return;
      var item = document.getElementById('field_' + f.id);
      if (!item) return;
      var input = item.querySelector('.field-input, .field-select, textarea');
      if (f.field_type === 'table') {
        try {
          var dataEl = document.getElementById('table_data_' + f.id);
          var data = JSON.parse((dataEl && dataEl.value) || '[]');
          data.forEach(function (row) {
            Object.keys(row).forEach(function (ck) {
              context[key + '.' + ck] = parseFloat(row[ck]) || 0;
            });
          });
        } catch (e) {}
      } else if (input) {
        var val = parseFloat(input.value);
        context[key] = isNaN(val) ? (input.value || 0) : val;
      }
    });
    return context;
  }

  function recalcField(el) {
    var fid = parseInt(el.id.replace('calc_', ''));
    var formula = el.dataset.formula;
    var decimals = parseInt(el.dataset.decimals || 2);
    var context = buildCalcContext(window.CT_fields || []);
    try {
      var result = safeEval(formula, context);
      if (typeof result === 'number') { result = result.toFixed(decimals); }
      el.value = result;
      var hiddenInput = document.getElementById('calc_input_' + fid);
      if (hiddenInput) hiddenInput.value = result;
    } catch (e) { el.value = ''; el.placeholder = 'error'; }
  }

  function recalcAllFields() {
    document.querySelectorAll('.calc-result').forEach(function (el) { recalcField(el); });
  }

  function triggerCalc(changedId) {
    var fieldDefs = window.CT_fields || [];
    var changedField = fieldDefs.find(function (f) { return f.id === changedId; });
    if (!changedField || !changedField.key) return;
    var changedKey = changedField.key;
    document.querySelectorAll('.calc-result').forEach(function (el) {
      var depends = [];
      try { depends = JSON.parse(el.dataset.depends || '[]'); } catch (e) {}
      if (depends.indexOf(changedKey) >= 0) { recalcField(el); }
    });
  }

  window.CT_safeEval = safeEval;
  window.CT_recalcField = recalcField;
  window.CT_recalcAllFields = recalcAllFields;
  window.CT_triggerCalc = triggerCalc;
})();
