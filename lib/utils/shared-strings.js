const SharedStringXform = require('../xlsx/xform/strings/shared-string-xform');

class SharedStrings {
  constructor() {
    this._values = [];
    this._totalRefs = 0;
    this._hash = Object.create(null);
    this._rich = Object.create(null);
    this._xform = new SharedStringXform();
  }

  get count() {
    return this._values.length;
  }

  get values() {
    return this._values;
  }

  get totalRefs() {
    return this._totalRefs;
  }

  getString(index) {
    return this._values[index];
  }

  add(value) {
    const hash = value.richText ? this._rich : this._hash;
    const key = value.richText ? this._xform.toXml(value) : value;
    let index = hash[key];
    if (index === undefined) {
      index = hash[key] = this._values.length;
      this._values.push(value);
    }
    this._totalRefs++;
    return index;
  }
}

module.exports = SharedStrings;
