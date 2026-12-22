const colCache = require('../utils/col-cache');

const {hasOwnProperty} = Object.prototype;

class DataValidations {
  constructor(model) {
    this.model = model || {};
  }

  get model() {
    return this._model;
  }

  set model(value) {
    this._model = value;
    this._ranges = undefined;
  }

  add(address, validation) {
    if (typeof address === 'string' && address.includes(':')) {
      this._ranges = undefined;
    }
    return (this._model[address] = validation);
  }

  find(address) {
    const {model} = this;
    if (hasOwnProperty.call(model, address)) {
      return model[address];
    }
    // The model can also hold range entries (e.g. 'A1:A1048576'): large
    // ranges read from a file are not expanded to one entry per cell. They
    // are listed once rather than on every miss, as the model can hold a
    // million cell entries. Range entries put straight into the model after
    // a find() are not seen; use add().
    if (!this._ranges) {
      this._ranges = Object.keys(model)
        .filter(key => key.includes(':'))
        .map(key => Object.assign({key}, colCache.decode(key)));
    }
    let cell;
    for (const range of this._ranges) {
      if (model[range.key] !== undefined) {
        cell = cell || colCache.decodeAddress(address);
        if (
          cell.row >= range.top &&
          cell.row <= range.bottom &&
          cell.col >= range.left &&
          cell.col <= range.right
        ) {
          return model[range.key];
        }
      }
    }
    return undefined;
  }

  remove(address) {
    this._model[address] = undefined;
  }
}

module.exports = DataValidations;
