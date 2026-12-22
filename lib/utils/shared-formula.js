const colCache = require('./col-cache');

// Candidate references are found by a scan that matches what
// /(([a-z_\-0-9]*)!)?([a-z0-9_$]{2,})([(])?/gi would. The regex rescans the
// run of sheet name characters from every position in it, so a long run
// (e.g. 60000 '-') took seconds; the scan reads it once.
const sheetCharRx = /[a-z_\-0-9]/i;
const addrCharRx = /[a-z0-9_$]/i;
const CRrx = /^([$])?([a-z]+)([$])?([1-9][0-9]*)$/i;

// end of the run of characters matching rx that starts at position i
function runEnd(formula, i, rx) {
  let end = i;
  while (end < formula.length && rx.test(formula[end])) {
    end++;
  }
  return end;
}

function slideReference(refMatch, sheet, addrPart, trailingParen, offset, to) {
  if (trailingParen) {
    return refMatch;
  }
  const match = CRrx.exec(addrPart);
  if (match) {
    const colDollar = match[1];
    const colStr = match[2].toUpperCase();
    const rowDollar = match[3];
    const rowStr = match[4];
    if (colStr.length > 3 || (colStr.length === 3 && colStr > 'XFD')) {
      // > XFD is the highest col number in excel 2007 and beyond, so this is a named range
      return refMatch;
    }
    let col = colCache.l2n(colStr);
    let row = parseInt(rowStr, 10);
    if (!colDollar) {
      col += to.col - offset.col;
    }
    if (!rowDollar) {
      row += to.row - offset.row;
    }
    const res =
      (sheet || '') +
      (colDollar || '') +
      colCache.n2l(col) +
      (rowDollar || '') +
      row;
    return res;
  }
  return refMatch;
}

function slideFormula(formula, fromCell, toCell) {
  const offset = colCache.decode(fromCell);
  const to = colCache.decode(toCell);
  let result = '';
  let i = 0;
  // end of the run of sheet name characters containing i; it stays valid
  // while i is inside the run
  let sheetEnd = -1;
  while (i < formula.length) {
    if (sheetEnd <= i) {
      sheetEnd = runEnd(formula, i, sheetCharRx);
    }
    // a sheet name and '!' are only taken if a reference follows them
    let sheet;
    let addrStart = i;
    let addrEnd = i;
    if (formula[sheetEnd] === '!') {
      addrEnd = runEnd(formula, sheetEnd + 1, addrCharRx);
      if (addrEnd - sheetEnd > 2) {
        sheet = formula.substring(i, sheetEnd + 1);
        addrStart = sheetEnd + 1;
      }
    }
    if (sheet === undefined) {
      addrEnd = runEnd(formula, i, addrCharRx);
    }
    if (addrEnd - addrStart >= 2) {
      const trailingParen = formula[addrEnd] === '(' ? '(' : undefined;
      const end = trailingParen ? addrEnd + 1 : addrEnd;
      const refMatch = formula.substring(i, end);
      const addrPart = formula.substring(addrStart, addrEnd);
      result += slideReference(
        refMatch,
        sheet,
        addrPart,
        trailingParen,
        offset,
        to
      );
      i = end;
    } else {
      result += formula[i];
      i++;
    }
  }
  return result;
}

module.exports = {
  slideFormula,
};
