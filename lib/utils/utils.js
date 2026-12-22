const fs = require('fs');

// Removes every [...] section, as fmt.replace(/\[[^\]]*]/g, '') would, in
// linear time: that regex is quadratic on a long run of '[' with no ']', and
// a number format comes from the file.
function removeBrackets(fmt) {
  let result = '';
  let start = 0;
  for (;;) {
    const open = fmt.indexOf('[', start);
    const close = open === -1 ? -1 : fmt.indexOf(']', open + 1);
    if (close === -1) {
      // no complete [...] left
      return result + fmt.slice(start);
    }
    result += fmt.slice(start, open);
    start = close + 1;
  }
}

function testDateFmt(fmt) {
  // must remove all chars inside [] and then quotes
  const stripped = removeBrackets(String(fmt)).replace(/"[^"]*"/g, '');
  // then check for date formatting chars
  return /[ymdhMsb]/.test(stripped);
}

const DATE_FMT_CACHE_SIZE = 1000;
const dateFmtCache = new Map();

// useful stuff
const inherits = function(cls, superCtor, statics, prototype) {
  // eslint-disable-next-line no-underscore-dangle
  cls.super_ = superCtor;

  if (!prototype) {
    prototype = statics;
    statics = null;
  }

  if (statics) {
    Object.keys(statics).forEach(i => {
      Object.defineProperty(
        cls,
        i,
        Object.getOwnPropertyDescriptor(statics, i)
      );
    });
  }

  const properties = {
    constructor: {
      value: cls,
      enumerable: false,
      writable: false,
      configurable: true,
    },
  };
  if (prototype) {
    Object.keys(prototype).forEach(i => {
      properties[i] = Object.getOwnPropertyDescriptor(prototype, i);
    });
  }

  cls.prototype = Object.create(superCtor.prototype, properties);
};

// eslint-disable-next-line no-control-regex
const xmlTextEscapeRegex = /[<>&'"\x7F\x00-\x08\x0B-\x1F\uFFFE\uFFFF]/;
// eslint-disable-next-line no-control-regex
const xmlAttributeEscapeRegex = /[<>&'"\x7F\x00-\x1F\uFFFE\uFFFF]/;
const utils = {
  nop() {},
  promiseImmediate(value) {
    return new Promise(resolve => {
      if (global.setImmediate) {
        setImmediate(() => {
          resolve(value);
        });
      } else {
        // poorman's setImmediate - must wait at least 1ms
        setTimeout(() => {
          resolve(value);
        }, 1);
      }
    });
  },
  inherits,
  dateToExcel(d, date1904) {
    const days = d.getTime() / (24 * 3600 * 1000);
    return 25569 + days - (date1904 ? 1462 : 0);
  },
  excelToDate(v, date1904) {
    const millisecondSinceEpoch = Math.round(
      (v - 25569 + (date1904 ? 1462 : 0)) * 24 * 3600 * 1000
    );
    return new Date(millisecondSinceEpoch);
  },
  parsePath(filepath) {
    const last = filepath.lastIndexOf('/');
    return {
      path: filepath.substring(0, last),
      name: filepath.substring(last + 1),
    };
  },
  getRelsPath(filepath) {
    const path = utils.parsePath(filepath);
    return `${path.path}/_rels/${path.name}.rels`;
  },
  xmlEncode(text, isAttribute = false) {
    const regex = isAttribute ? xmlAttributeEscapeRegex : xmlTextEscapeRegex;
    const regexResult = regex.exec(text);
    if (!regexResult) return text;

    let result = '';
    let escape = '';
    let lastIndex = 0;
    let i = regexResult.index;
    for (; i < text.length; i++) {
      const charCode = text.charCodeAt(i);
      switch (charCode) {
        // XML parsers normalize literal whitespace in attributes and CR in text.
        case 9:
        case 10:
          if (!isAttribute) continue;
          escape = charCode === 9 ? '&#x9;' : '&#xA;';
          break;
        case 13:
          escape = '&#xD;';
          break;
        case 34: // "
          escape = '&quot;';
          break;
        case 38: // &
          escape = '&amp;';
          break;
        case 39: // '
          escape = '&apos;';
          break;
        case 60: // <
          escape = '&lt;';
          break;
        case 62: // >
          escape = '&gt;';
          break;
        case 127:
        case 65534: // U+FFFE
        case 65535: // U+FFFF
          escape = '';
          break;
        default: {
          if (
            charCode <= 31 &&
            (charCode <= 8 || (charCode >= 11 && charCode !== 13))
          ) {
            escape = '';
            break;
          }
          continue;
        }
      }
      if (lastIndex !== i) result += text.substring(lastIndex, i);
      lastIndex = i + 1;
      if (escape) result += escape;
    }
    if (lastIndex !== i) return result + text.substring(lastIndex, i);
    return result;
  },
  // OOXML string values (ST_Xstring: <t>, <v>) write a character as _xHHHH_.
  // Escape the underscore of text that already looks like that, so it loads
  // back as the literal text.
  ooxmlEscape(text) {
    if (typeof text !== 'string') return text;
    return text.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_');
  },
  ooxmlUnescape(text) {
    if (typeof text !== 'string') return text;
    return text.replace(/_x([0-9A-Fa-f]{4})_/g, ($0, $1) =>
      String.fromCharCode(parseInt($1, 16))
    );
  },
  xmlDecode(text) {
    return text.replace(/&([a-z]*);/g, c => {
      switch (c) {
        case '&lt;':
          return '<';
        case '&gt;':
          return '>';
        case '&amp;':
          return '&';
        case '&apos;':
          return '\'';
        case '&quot;':
          return '"';
        default:
          return c;
      }
    });
  },
  validInt(value) {
    const i = parseInt(value, 10);
    return !Number.isNaN(i) ? i : 0;
  },

  isDateFmt(fmt) {
    if (!fmt) {
      return false;
    }
    // called for every number cell, with the few formats a workbook has
    let result = dateFmtCache.get(fmt);
    if (result === undefined) {
      result = testDateFmt(fmt);
      if (dateFmtCache.size >= DATE_FMT_CACHE_SIZE) {
        dateFmtCache.clear();
      }
      dateFmtCache.set(fmt, result);
    }
    return result;
  },

  fs: {
    exists(path) {
      return new Promise(resolve => {
        fs.access(path, fs.constants.F_OK, err => {
          resolve(!err);
        });
      });
    },
  },

  toIsoDateString(dt) {
    return dt.toIsoString().subsstr(0, 10);
  },

  parseBoolean(value) {
    return value === true || value === 'true' || value === 1 || value === '1';
  },

  // An image's extension becomes part of its zip entry name and content
  // type, so it must not contain a path (e.g. 'png/../../evil').
  validateImageExtension(extension) {
    if (typeof extension !== 'string' || !/^[a-z0-9]{1,10}$/i.test(extension)) {
      throw new Error(
        `Invalid image extension: ${JSON.stringify(extension)}. Use letters and digits only, e.g. 'png' or 'jpeg'.`
      );
    }
  },
};

module.exports = utils;
