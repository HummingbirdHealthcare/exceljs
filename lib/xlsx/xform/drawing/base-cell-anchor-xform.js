const BaseXform = require('../base-xform');

class BaseCellAnchorXform extends BaseXform {
  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case this.tag:
        this.reset();
        this.model = {
          range: {
            editAs: node.attributes.editAs || 'oneCell',
          },
        };
        break;
      default:
        this.parser = this.mapXform(node.name);
        if (this.parser) {
          this.parser.parseOpen(node);
        }
        break;
    }
    return true;
  }

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  reconcilePicture(model, options) {
    if (model && model.rId) {
      const rel = options.rels[model.rId];
      if (!rel || typeof rel.Target !== 'string') {
        return undefined;
      }
      // Was /.*\/media\/(.+[.][a-zA-Z]{3,4})/, which backtracks in cubic time
      // on a long Target (an 8 KB file took 25 s to load)
      const mediaPos = rel.Target.lastIndexOf('/media/');
      const match = mediaPos !== -1 && /^(.+[.][a-zA-Z]{3,4})/.exec(rel.Target.slice(mediaPos + 7));
      if (match) {
        const name = match[1];
        const mediaId = options.mediaIndex[name];
        return options.media[mediaId];
      }
    }
    return undefined;
  }
}

module.exports = BaseCellAnchorXform;
