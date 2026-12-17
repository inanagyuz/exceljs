const CompositeXform = require('../../composite-xform');

const ColorXform = require('../../style/color-xform');
const CfvoXform = require('./cfvo-xform');

class DatabarXform extends CompositeXform {
  constructor() {
    super();

    this.map = {
      cfvo: (this.cfvoXform = new CfvoXform()),
      color: (this.colorXform = new ColorXform()),
    };
  }

  get tag() {
    return 'dataBar';
  }

  render(xmlStream, model) {
    xmlStream.openNode(this.tag);

    const thresholds = model.cfvo || [{type: 'min'}, {type: 'max'}];
    thresholds.forEach(cfvo => {
      // Otomatik sınırlar yalnızca x14 içinde geçerli.
      if (cfvo.type === 'autoMin' || cfvo.type === 'autoMax') {
        this.cfvoXform.render(xmlStream, {type: cfvo.type === 'autoMin' ? 'min' : 'max'});
      } else {
        this.cfvoXform.render(xmlStream, cfvo);
      }
    });
    this.colorXform.render(xmlStream, model.color || {argb: 'FF638EC6'});

    xmlStream.closeNode();
  }

  createNewModel() {
    return {
      cfvo: [],
    };
  }

  onParserClose(name, parser) {
    switch (name) {
      case 'cfvo':
        this.model.cfvo.push(parser.model);
        break;
      case 'color':
        this.model.color = parser.model;
        break;
    }
  }
}

module.exports = DatabarXform;
