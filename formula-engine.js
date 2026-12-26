/**
 * Safe Excel Formula Parser & Evaluator (no eval)
 * Supports cell references, ranges, , and ; separators, and 30+ core Excel functions.
 */
(function (global) {
  'use strict';

  function colToIndex(colStr) {
    var col = colStr.toUpperCase();
    var idx = 0;
    for (var i = 0; i < col.length; i++) {
      idx = idx * 26 + (col.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function parseCellRef(ref) {
    var m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref.trim());
    if (!m) return null;
    return { col: colToIndex(m[1]), row: parseInt(m[2], 10) - 1 };
  }

  function getCellValue(grid, r, c) {
    if (!grid || r < 0 || r >= grid.length) return '';
    var row = grid[r];
    if (!row || c < 0 || c >= row.length) return '';
    return row[c];
  }

  function getRangeValues(grid, startRef, endRef) {
    var s = parseCellRef(startRef);
    var e = parseCellRef(endRef);
    if (!s || !e) throw new Error('#REF!');
    var r1 = Math.min(s.row, e.row), r2 = Math.max(s.row, e.row);
    var c1 = Math.min(s.col, e.col), c2 = Math.max(s.col, e.col);
    var matrix = [];
    for (var r = r1; r <= r2; r++) {
      var rowArr = [];
      for (var c = c1; c <= c2; c++) {
        rowArr.push(getCellValue(grid, r, c));
      }
      matrix.push(rowArr);
    }
    return { __isRange: true, matrix: matrix, rows: r2 - r1 + 1, cols: c2 - c1 + 1 };
  }

  function flattenRange(val) {
    if (val && val.__isRange) {
      var out = [];
      for (var r = 0; r < val.matrix.length; r++) {
        for (var c = 0; c < val.matrix[r].length; c++) {
          out.push(val.matrix[r][c]);
        }
      }
      return out;
    }
    return [val];
  }

  function toNumber(v) {
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (v === '' || v === null || v === undefined) return 0;
    var n = Number(String(v).replace(/,/g, '').trim());
    if (isNaN(n)) throw new Error('#VALUE!');
    return n;
  }

  function toBool(v) {
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    var s = String(v).trim().toUpperCase();
    if (s === 'TRUE') return true;
    if (s === 'FALSE' || s === '') return false;
    throw new Error('#VALUE!');
  }

  function matchesCriteria(cellVal, criteria) {
    var critStr = String(criteria);
    var m = /^(>=|<=|<>|>|<|=)(.*)$/.exec(critStr);
    if (m) {
      var op = m[1];
      var targetRaw = m[2];
      var numCell = Number(cellVal);
      var numTarget = Number(targetRaw);
      var useNum = cellVal !== '' && targetRaw !== '' && !isNaN(numCell) && !isNaN(numTarget);
      var a = useNum ? numCell : String(cellVal).toLowerCase();
      var b = useNum ? numTarget : targetRaw.toLowerCase();
      if (op === '=') return a === b;
      if (op === '<>') return a !== b;
      if (op === '>') return a > b;
      if (op === '<') return a < b;
      if (op === '>=') return a >= b;
      if (op === '<=') return a <= b;
    }
    if (typeof criteria === 'number' && typeof cellVal === 'number') {
      return cellVal === criteria;
    }
    return String(cellVal).toLowerCase() === critStr.toLowerCase();
  }

  function tokenize(expr) {
    var tokens = [];
    var i = 0;
    while (i < expr.length) {
      var ch = expr[i];
      if (/\s/.test(ch)) { i++; continue; }

      // String literal
      if (ch === '"') {
        var str = '';
        i++;
        while (i < expr.length) {
          if (expr[i] === '"' && expr[i + 1] === '"') {
            str += '"';
            i += 2;
          } else if (expr[i] === '"') {
            i++;
            break;
          } else {
            str += expr[i++];
          }
        }
        tokens.push({ type: 'STRING', value: str });
        continue;
      }

      // Multi-char operators
      var two = expr.slice(i, i + 2);
      if (two === '>=' || two === '<=' || two === '<>') {
        tokens.push({ type: 'OP', value: two });
        i += 2;
        continue;
      }

      if ('+-*/^&=<>'.indexOf(ch) !== -1) {
        tokens.push({ type: 'OP', value: ch });
        i++;
        continue;
      }

      if (ch === '(' || ch === ')' || ch === ',' || ch === ';' || ch === ':' || ch === '%') {
        tokens.push({ type: ch, value: ch });
        i++;
        continue;
      }

      // Number
      if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(expr[i + 1] || ''))) {
        var numStr = '';
        while (i < expr.length && /[0-9.]/.test(expr[i])) {
          numStr += expr[i++];
        }
        tokens.push({ type: 'NUMBER', value: parseFloat(numStr) });
        continue;
      }

      // Identifier (function name, cell ref, TRUE/FALSE)
      if (/[A-Za-z_$]/.test(ch)) {
        var id = '';
        while (i < expr.length && /[A-Za-z0-9_.$]/.test(expr[i])) {
          id += expr[i++];
        }
        tokens.push({ type: 'IDENT', value: id });
        continue;
      }

      throw new Error('#NAME?');
    }
    return tokens;
  }

  function evaluate(formulaStr, grid) {
    if (typeof formulaStr !== 'string') return { ok: true, value: formulaStr };
    var trimmed = formulaStr.trim();
    if (!trimmed.startsWith('=')) return { ok: true, value: trimmed };

    var expr = trimmed.slice(1).trim();
    if (!expr) return { ok: false, error: '#VALUE!' };

    try {
      var tokens = tokenize(expr);
      var pos = 0;

      function peek(offset) {
        return tokens[pos + (offset || 0)] || null;
      }
      function consume() {
        return tokens[pos++];
      }

      function parseComparison() {
        var left = parseConcat();
        while (peek() && peek().type === 'OP' && ['=', '<>', '>', '<', '>=', '<='].indexOf(peek().value) !== -1) {
          var op = consume().value;
          var right = parseConcat();
          var a = left, b = right;
          if (typeof a === 'string' && typeof b === 'string') {
            a = a.toLowerCase();
            b = b.toLowerCase();
          }
          if (op === '=') left = a === b;
          else if (op === '<>') left = a !== b;
          else if (op === '>') left = a > b;
          else if (op === '<') left = a < b;
          else if (op === '>=') left = a >= b;
          else if (op === '<=') left = a <= b;
        }
        return left;
      }

      function parseConcat() {
        var left = parseAddSub();
        while (peek() && peek().type === 'OP' && peek().value === '&') {
          consume();
          var right = parseAddSub();
          left = String(left === undefined || left === null ? '' : left) + String(right === undefined || right === null ? '' : right);
        }
        return left;
      }

      function parseAddSub() {
        var left = parseMulDiv();
        while (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
          var op = consume().value;
          var right = parseMulDiv();
          left = op === '+' ? toNumber(left) + toNumber(right) : toNumber(left) - toNumber(right);
        }
        return left;
      }

      function parseMulDiv() {
        var left = parsePower();
        while (peek() && peek().type === 'OP' && (peek().value === '*' || peek().value === '/')) {
          var op = consume().value;
          var right = parsePower();
          if (op === '*') left = toNumber(left) * toNumber(right);
          else {
            var d = toNumber(right);
            if (d === 0) throw new Error('#DIV/0!');
            left = toNumber(left) / d;
          }
        }
        return left;
      }

      function parsePower() {
        var left = parseUnary();
        if (peek() && peek().type === 'OP' && peek().value === '^') {
          consume();
          var right = parsePower();
          left = Math.pow(toNumber(left), toNumber(right));
        }
        return left;
      }

      function parseUnary() {
        if (peek() && peek().type === 'OP' && (peek().value === '-' || peek().value === '+')) {
          var op = consume().value;
          var val = parseUnary();
          return op === '-' ? -toNumber(val) : toNumber(val);
        }
        return parsePostfix();
      }

      function parsePostfix() {
        var val = parsePrimary();
        while (peek() && peek().type === '%') {
          consume();
          val = toNumber(val) / 100;
        }
        return val;
      }

      function parsePrimary() {
        var t = peek();
        if (!t) throw new Error('#VALUE!');

        if (t.type === 'NUMBER') { consume(); return t.value; }
        if (t.type === 'STRING') { consume(); return t.value; }

        if (t.type === '(') {
          consume();
          var inside = parseComparison();
          if (!peek() || peek().type !== ')') throw new Error('#VALUE!');
          consume();
          return inside;
        }

        if (t.type === 'IDENT') {
          consume();
          var upper = t.value.toUpperCase();

          // Function call
          if (peek() && peek().type === '(') {
            consume();
            if (upper === 'IFERROR') {
              var errVal = null;
              var hadErr = false;
              try {
                errVal = parseComparison();
              } catch (e) {
                hadErr = true;
                // Skip remaining tokens of arg 1 up to matching top-level comma/semicolon
                var depth = 0;
                while (peek()) {
                  if (peek().type === '(') depth++;
                  else if (peek().type === ')') {
                    if (depth === 0) break;
                    depth--;
                  } else if (depth === 0 && (peek().type === ',' || peek().type === ';')) {
                    break;
                  }
                  consume();
                }
              }
              if (peek() && (peek().type === ',' || peek().type === ';')) {
                consume();
              } else {
                throw new Error('#VALUE!');
              }
              var fallbackVal = null;
              if (hadErr) {
                fallbackVal = parseComparison();
              } else {
                // Skip arg 2 without throwing
                var d2 = 0;
                while (peek()) {
                  if (peek().type === '(') d2++;
                  else if (peek().type === ')') {
                    if (d2 === 0) break;
                    d2--;
                  }
                  consume();
                }
              }
              if (!peek() || peek().type !== ')') throw new Error('#VALUE!');
              consume();
              return hadErr ? fallbackVal : errVal;
            }

            var args = [];
            if (peek() && peek().type !== ')') {
              while (true) {
                args.push(parseComparison());
                if (peek() && (peek().type === ',' || peek().type === ';')) {
                  consume();
                } else {
                  break;
                }
              }
            }
            if (!peek() || peek().type !== ')') throw new Error('#VALUE!');
            consume();
            return callFunction(upper, args);
          }

          if (upper === 'TRUE') return true;
          if (upper === 'FALSE') return false;

          // Range A1:B5
          if (peek() && peek().type === ':') {
            consume();
            var endTok = consume();
            if (!endTok || endTok.type !== 'IDENT') throw new Error('#REF!');
            return getRangeValues(grid, t.value, endTok.value);
          }

          // Single cell ref
          var cell = parseCellRef(t.value);
          if (cell) {
            return getCellValue(grid, cell.row, cell.col);
          }

          throw new Error('#NAME?');
        }

        throw new Error('#VALUE!');
      }

      function callFunction(fn, args) {
        function numericValues(list) {
          var nums = [];
          list.forEach(function (item) {
            flattenRange(item).forEach(function (v) {
              if (typeof v === 'number') nums.push(v);
              else if (v !== '' && !isNaN(Number(v)) && typeof v !== 'boolean') nums.push(Number(v));
            });
          });
          return nums;
        }

        switch (fn) {
          case 'SUM': {
            return numericValues(args).reduce(function (a, b) { return a + b; }, 0);
          }
          case 'AVERAGE': {
            var nums = numericValues(args);
            if (!nums.length) throw new Error('#DIV/0!');
            return nums.reduce(function (a, b) { return a + b; }, 0) / nums.length;
          }
          case 'COUNT': {
            return numericValues(args).length;
          }
          case 'COUNTA': {
            var countA = 0;
            args.forEach(function (item) {
              flattenRange(item).forEach(function (v) {
                if (v !== '' && v !== null && v !== undefined) countA++;
              });
            });
            return countA;
          }
          case 'COUNTBLANK': {
            var blanks = 0;
            args.forEach(function (item) {
              flattenRange(item).forEach(function (v) {
                if (v === '' || v === null || v === undefined) blanks++;
              });
            });
            return blanks;
          }
          case 'MIN': {
            var mn = numericValues(args);
            return mn.length ? Math.min.apply(null, mn) : 0;
          }
          case 'MAX': {
            var mx = numericValues(args);
            return mx.length ? Math.max.apply(null, mx) : 0;
          }
          case 'ABS': return Math.abs(toNumber(args[0]));
          case 'ROUND': {
            var num = toNumber(args[0]);
            var dig = args.length > 1 ? toNumber(args[1]) : 0;
            var factor = Math.pow(10, dig);
            return Math.round(num * factor) / factor;
          }
          case 'ROUNDUP': {
            var nu = toNumber(args[0]);
            var du = args.length > 1 ? toNumber(args[1]) : 0;
            var fu = Math.pow(10, du);
            return (nu >= 0 ? Math.ceil(nu * fu) : Math.floor(nu * fu)) / fu;
          }
          case 'ROUNDDOWN': {
            var nd = toNumber(args[0]);
            var dd = args.length > 1 ? toNumber(args[1]) : 0;
            var fd = Math.pow(10, dd);
            return Math.trunc(nd * fd) / fd;
          }
          case 'IF': {
            var cond = toBool(args[0]);
            return cond ? (args.length > 1 ? args[1] : true) : (args.length > 2 ? args[2] : false);
          }
          case 'IFS': {
            for (var i = 0; i < args.length; i += 2) {
              if (toBool(args[i])) return args[i + 1];
            }
            throw new Error('#N/A');
          }
          case 'AND': {
            return args.every(function (a) { return toBool(a); });
          }
          case 'OR': {
            return args.some(function (a) { return toBool(a); });
          }
          case 'NOT': {
            return !toBool(args[0]);
          }
          case 'IFERROR': {
            // Note: errors during arg eval bubble unless caught; handle inside simple cases too
            return args[0];
          }
          case 'LEN': return String(args[0] || '').length;
          case 'TRIM': return String(args[0] || '').trim().replace(/\s+/g, ' ');
          case 'UPPER': return String(args[0] || '').toUpperCase();
          case 'LOWER': return String(args[0] || '').toLowerCase();
          case 'PROPER': {
            return String(args[0] || '').toLowerCase().replace(/\b\w/g, function (c) { return c.toUpperCase(); });
          }
          case 'LEFT': {
            var sL = String(args[0] || '');
            var nL = args.length > 1 ? toNumber(args[1]) : 1;
            return sL.slice(0, nL);
          }
          case 'RIGHT': {
            var sR = String(args[0] || '');
            var nR = args.length > 1 ? toNumber(args[1]) : 1;
            return nR === 0 ? '' : sR.slice(-nR);
          }
          case 'MID': {
            var sM = String(args[0] || '');
            var startM = toNumber(args[1]) - 1;
            var lenM = toNumber(args[2]);
            return sM.substr(Math.max(0, startM), lenM);
          }
          case 'CONCAT': {
            return args.map(function (a) { return flattenRange(a).join(''); }).join('');
          }
          case 'TEXTJOIN': {
            var delim = String(args[0] || '');
            var ignoreEmpty = toBool(args[1]);
            var items = [];
            for (var tj = 2; tj < args.length; tj++) {
              flattenRange(args[tj]).forEach(function (v) {
                if (!ignoreEmpty || String(v) !== '') items.push(String(v));
              });
            }
            return items.join(delim);
          }
          case 'COUNTIF': {
            var rng = flattenRange(args[0]);
            var crit = args[1];
            return rng.filter(function (v) { return matchesCriteria(v, crit); }).length;
          }
          case 'SUMIF': {
            var cRng = flattenRange(args[0]);
            var cCrit = args[1];
            var sRng = args.length > 2 ? flattenRange(args[2]) : cRng;
            var total = 0;
            for (var si = 0; si < cRng.length; si++) {
              if (matchesCriteria(cRng[si], cCrit)) {
                var val = Number(sRng[si]);
                if (!isNaN(val)) total += val;
              }
            }
            return total;
          }
          case 'SUMIFS': {
            var sumVals = flattenRange(args[0]);
            var totalS = 0;
            for (var idx = 0; idx < sumVals.length; idx++) {
              var ok = true;
              for (var p = 1; p < args.length; p += 2) {
                var crRange = flattenRange(args[p]);
                var crVal = args[p + 1];
                if (!matchesCriteria(crRange[idx], crVal)) { ok = false; break; }
              }
              if (ok) {
                var nv = Number(sumVals[idx]);
                if (!isNaN(nv)) totalS += nv;
              }
            }
            return totalS;
          }
          case 'COUNTIFS': {
            var firstR = flattenRange(args[0]);
            var cnt = 0;
            for (var ci = 0; ci < firstR.length; ci++) {
              var matchAll = true;
              for (var cp = 0; cp < args.length; cp += 2) {
                var rr = flattenRange(args[cp]);
                if (!matchesCriteria(rr[ci], args[cp + 1])) { matchAll = false; break; }
              }
              if (matchAll) cnt++;
            }
            return cnt;
          }
          case 'VLOOKUP': {
            var key = args[0];
            var tbl = args[1];
            var colIdx = toNumber(args[2]);
            if (!tbl || !tbl.__isRange) throw new Error('#VALUE!');
            if (colIdx < 1 || colIdx > tbl.cols) throw new Error('#REF!');
            for (var vr = 0; vr < tbl.matrix.length; vr++) {
              if (String(tbl.matrix[vr][0]).toLowerCase() === String(key).toLowerCase()) {
                return tbl.matrix[vr][colIdx - 1];
              }
            }
            throw new Error('#N/A');
          }
          case 'XLOOKUP': {
            var xKey = args[0];
            var xLook = flattenRange(args[1]);
            var xRet = flattenRange(args[2]);
            for (var xi = 0; xi < xLook.length; xi++) {
              if (String(xLook[xi]).toLowerCase() === String(xKey).toLowerCase()) {
                return xRet[xi];
              }
            }
            if (args.length >= 4) return args[3];
            throw new Error('#N/A');
          }
          case 'MATCH': {
            var mKey = args[0];
            var mArr = flattenRange(args[1]);
            for (var mi = 0; mi < mArr.length; mi++) {
              if (String(mArr[mi]).toLowerCase() === String(mKey).toLowerCase()) {
                return mi + 1;
              }
            }
            throw new Error('#N/A');
          }
          case 'INDEX': {
            var iArr = args[0];
            var rNum = toNumber(args[1]);
            var cNum = args.length > 2 ? toNumber(args[2]) : 1;
            if (!iArr || !iArr.__isRange) throw new Error('#VALUE!');
            if (rNum < 1 || rNum > iArr.rows || cNum < 1 || cNum > iArr.cols) throw new Error('#REF!');
            return iArr.matrix[rNum - 1][cNum - 1];
          }
          case 'SUMPRODUCT': {
            var arrays = args.map(flattenRange);
            var len = arrays[0].length;
            var spTotal = 0;
            for (var sp = 0; sp < len; sp++) {
              var prod = 1;
              for (var aIdx = 0; aIdx < arrays.length; aIdx++) {
                prod *= toNumber(arrays[aIdx][sp]);
              }
              spTotal += prod;
            }
            return spTotal;
          }
          case 'TODAY': {
            var d = new Date();
            return d.toLocaleDateString('id-ID');
          }
          default:
            throw new Error('#NAME?');
        }
      }

      // Special wrapper: allow IFERROR(...) to catch errors from inner expression cleanly
      var ifErrMatch = /^IFERROR\((.+)[,;]([^,;)]+)\)$/i.exec(expr);
      if (ifErrMatch) {
        var innerRes = evaluate('=' + ifErrMatch[1], grid);
        if (!innerRes.ok) {
          var fallbackRes = evaluate('=' + ifErrMatch[2], grid);
          return fallbackRes.ok ? fallbackRes : { ok: true, value: ifErrMatch[2].replace(/^"|"$/g, '') };
        }
        return innerRes;
      }

      var result = parseComparison();
      if (pos < tokens.length) throw new Error('#VALUE!');
      if (result && result.__isRange) throw new Error('#VALUE!');
      return { ok: true, value: result };
    } catch (err) {
      var code = err && err.message && err.message.startsWith('#') ? err.message : '#ERROR!';
      return { ok: false, error: code };
    }
  }

  global.ExcelFormulaEngine = {
    evaluate: evaluate
  };
})(window);
