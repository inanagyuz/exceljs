const BaseXform = require('../base-xform');

const FilterColumnXform = require('./filter-column-xform');

class AutoFilterXform extends BaseXform {
  constructor() {
    super();

    this.map = {
      filterColumn: new FilterColumnXform(),
    };
  }

  get tag() {
    return 'autoFilter';
  }

  prepare(model) {
    model.columns.forEach((column, index) => {
      this.map.filterColumn.prepare(column, {index});
    });
  }

  render(xmlStream, model) {
    if (!model.autoFilterRef) {
      return false;
    }
    xmlStream.openNode(this.tag, {ref: model.autoFilterRef});

    model.columns.forEach(column => {
      this.map.filterColumn.render(xmlStream, column);
    });

    xmlStream.closeNode();
    return true;
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case this.tag:
        this.model = {
          autoFilterRef: node.attributes.ref,
          columns: [],
        };
        return true;

      default:
        if (Object.hasOwn(this.map, node.name)) {
          this.columnIndex = Number(node.attributes.colId);
          this.parser = this.map[node.name];
          this.parser.parseOpen(node);
        }
        return true;
    }
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        if (this.columnIndex >= 0 && this.columnIndex < 16384) {
          this.model.columns[this.columnIndex] = this.parser.model;
        }
        this.parser = undefined;
      }
      return true;
    }
    return name !== this.tag;
  }
}

module.exports = AutoFilterXform;
