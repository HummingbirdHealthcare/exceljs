// unzipper's index (require('unzipper')) also loads lib/Open, which
// requires the optional @aws-sdk/client-s3. Bundlers resolve that require
// at build time and fail when it isn't installed, so exceljs must load only
// the parts of unzipper it uses.
describe('unzipper entry points', () => {
  it('loading exceljs does not load unzipper/lib/Open', () => {
    verquire('exceljs');
    // the streaming reader is loaded lazily by some paths; load it directly
    verquire('stream/xlsx/workbook-reader');
    const loaded = Object.keys(require.cache).filter(file =>
      /[\\/]unzipper[\\/]lib[\\/]Open[\\/]/.test(file)
    );
    expect(loaded).to.deep.equal([]);
  });
});
