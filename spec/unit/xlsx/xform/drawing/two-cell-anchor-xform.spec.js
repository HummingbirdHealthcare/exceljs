const TwoCellAnchorXform = verquire('xlsx/xform/drawing/two-cell-anchor-xform');

describe('TwoCellAnchorXform', () => {
  describe('reconcile', () => {
    it('should not throw on null picture', () => {
      const twoCell = new TwoCellAnchorXform();
      expect(() => twoCell.reconcile({picture: null}, {})).to.not.throw();
    });
    it('should not throw on null tl', () => {
      const twoCell = new TwoCellAnchorXform();
      expect(() =>
        twoCell.reconcile({br: {col: 1, row: 1}}, {})
      ).to.not.throw();
    });
    it('should not throw on null br', () => {
      const twoCell = new TwoCellAnchorXform();
      expect(() =>
        twoCell.reconcile({tl: {col: 1, row: 1}}, {})
      ).to.not.throw();
    });
  });

  describe('reconcilePicture', () => {
    const options = {
      rels: {
        rId1: {Target: '../media/image1.png'},
        rId2: {Target: `${'/media/'.repeat(2000)}${'a'.repeat(8000)}`},
      },
      mediaIndex: {'image1.png': 0},
      media: [{name: 'image1'}],
    };

    it('finds the media named by the relationship', () => {
      const xform = new TwoCellAnchorXform();
      expect(xform.reconcilePicture({rId: 'rId1'}, options)).to.equal(options.media[0]);
    });

    it('handles a long relationship target quickly', function() {
      this.timeout(1000);
      const xform = new TwoCellAnchorXform();
      expect(xform.reconcilePicture({rId: 'rId2'}, options)).to.be.undefined();
    });

    it('handles a missing relationship', () => {
      const xform = new TwoCellAnchorXform();
      expect(xform.reconcilePicture({rId: 'rId9'}, options)).to.be.undefined();
    });
  });
});
