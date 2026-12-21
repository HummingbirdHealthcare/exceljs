const colCache = require('../utils/col-cache');

const {hasOwnProperty} = Object.prototype;

class DataValidations {
  constructor(model) {
    this.model = model || {};
  }

  add(address, validation) {
    return (this.model[address] = validation);
  }

  find(address) {
    if (hasOwnProperty.call(this.model, address)) {
      return this.model[address];
    }
    // The model can also hold range entries (e.g. 'A1:A1048576'): large
    // ranges read from a file are not expanded to one entry per cell.
    let cell;
    for (const key of Object.keys(this.model)) {
      if (key.includes(':') && this.model[key] !== undefined) {
        cell = cell || colCache.decodeAddress(address);
        const range = colCache.decode(key);
        if (
          cell.row >= range.top &&
          cell.row <= range.bottom &&
          cell.col >= range.left &&
          cell.col <= range.right
        ) {
          return this.model[key];
        }
      }
    }
    return undefined;
  }

  remove(address) {
    this.model[address] = undefined;
  }
}

module.exports = DataValidations;
