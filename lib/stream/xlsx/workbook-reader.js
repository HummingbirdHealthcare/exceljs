const fs = require('fs');
const {EventEmitter} = require('events');
const {PassThrough, Readable, Transform} = require('readable-stream');
const nodeStream = require('stream');
// Only the Parse stream: unzipper's index also loads its Open helpers, which
// require the optional @aws-sdk/client-s3, so bundlers (webpack, bun build)
// fail to resolve it in apps that bundle exceljs.
const UnzipParse = require('unzipper/lib/parse');
const tmp = require('tmp');
const iterateStream = require('../../utils/iterate-stream');
const parseSax = require('../../utils/parse-sax');

const StyleManager = require('../../xlsx/xform/style/styles-xform');
const WorkbookXform = require('../../xlsx/xform/book/workbook-xform');
const RelationshipsXform = require('../../xlsx/xform/core/relationships-xform');

const WorksheetReader = require('./worksheet-reader');
const HyperlinkReader = require('./hyperlink-reader');

tmp.setGracefulCleanup();

// Fails a stream with an error, once someone reads it: a stream destroyed
// before its reader has started (a worksheet the caller has not iterated yet)
// would otherwise emit an error nobody listens for, and leave the reader
// waiting for data that never comes.
function failStream(stream, error) {
  if (stream.destroyed) {
    return;
  }
  if (stream.listenerCount('data') || stream._readableState.flowing) {
    stream.destroy(error);
  } else {
    stream.once('resume', () => stream.destroy(error));
  }
}

// Deletes a worksheet's temp file right away. tmp's own cleanup callback
// unlinks asynchronously and stops tracking the file at once, so a process
// that exits (or crashes) before the unlink completes would leave the file
// behind. If the synchronous unlink fails, tmp still removes the file at exit.
function removeTempFile({path, tempFileCleanupCallback}) {
  try {
    fs.unlinkSync(path);
  } catch (error) {
    if (error.code !== 'ENOENT') return;
  }
  tempFileCleanupCallback();
}

class WorkbookReader extends EventEmitter {
  constructor(input, options = {}) {
    super();

    this.input = input;

    this.options = {
      worksheets: 'emit',
      sharedStrings: 'cache',
      hyperlinks: 'ignore',
      styles: 'ignore',
      entries: 'ignore',
      ...options,
    };

    this.styles = new StyleManager();
    this.styles.init();
  }

  _getStream(input) {
    if (input instanceof nodeStream.Readable || input instanceof Readable) {
      return input;
    }
    if (typeof input === 'string') {
      return fs.createReadStream(input);
    }
    throw new Error(`Could not recognise input: ${input}`);
  }

  async read(input, options) {
    try {
      for await (const {eventType, value} of this.parse(input, options)) {
        switch (eventType) {
          case 'shared-strings':
            this.emit(eventType, value);
            break;
          case 'worksheet':
            this.emit(eventType, value);
            await value.read();
            break;
          case 'hyperlinks':
            this.emit(eventType, value);
            break;
        }
      }
      this.emit('end');
      this.emit('finished');
    } catch (error) {
      this.emit('error', error);
    }
  }

  async *[Symbol.asyncIterator]() {
    for await (const {eventType, value} of this.parse()) {
      if (eventType === 'worksheet') {
        yield value;
      }
    }
  }

  async *parse(input, options) {
    if (options) this.options = options;
    const source = input || this.input;
    const stream = (this.stream = this._getStream(source));
    const zip = UnzipParse({forceStream: true});
    // pipe() does not pass the input's errors on (a missing file, a failed
    // download), and unzipper reports a truncated zip on the Parse stream
    // only, not on the entry being read: fail that entry's stream as well, or
    // whoever reads it waits forever.
    this._readError = null;
    const onError = error => {
      if (!this._readError) {
        this._readError = error;
      }
      if (this._entryCounter) {
        failStream(this._entryCounter.counter, error);
      }
    };
    const onInputError = error => {
      onError(error);
      zip.emit('error', error);
    };
    stream.on('error', onInputError);
    zip.on('error', onError);
    stream.pipe(zip);

    const maxUncompressedSize =
      this.options.maxUncompressedSize !== undefined
        ? this.options.maxUncompressedSize
        : WorkbookReader.DEFAULT_MAX_UNCOMPRESSED_SIZE;
    this._inflateBudget =
      maxUncompressedSize !== Infinity
        ? {max: maxUncompressedSize, remaining: maxUncompressedSize}
        : null;
    this._maxCachedPartSize =
      this.options.maxCachedPartSize !== undefined
        ? this.options.maxCachedPartSize
        : WorkbookReader.DEFAULT_MAX_CACHED_PART_SIZE;

    // worksheets, deferred for parsing after shared strings reading
    const waitingWorkSheets = [];
    let rawStream = null;

    try {
      yield* this._parseEntries(zip, waitingWorkSheets);

      while (waitingWorkSheets.length) {
        const {sheetNo, path} = waitingWorkSheets[0];
        rawStream = fs.createReadStream(path);
        // errors reach the worksheet's reader through its iterator. Once it is
        // done, the file may still be opening when it is deleted: ignore that.
        rawStream.on('error', () => {});
        let fileStream = rawStream;
        // TODO: Remove once node v8 is deprecated
        // Detect and upgrade old fileStreams
        if (!fileStream[Symbol.asyncIterator]) {
          fileStream = fileStream.pipe(new PassThrough());
        }
        yield* this._parseWorksheet(fileStream, sheetNo);
        // close the file if the caller skipped the worksheet
        rawStream.destroy();
        removeTempFile(waitingWorkSheets.shift());
      }
    } finally {
      // on an error, or when the caller stops early, delete the temp files now
      // rather than at process exit
      if (rawStream) {
        rawStream.destroy();
      }
      waitingWorkSheets.forEach(removeTempFile);
      // stop reading the input. A file the reader opened is closed; a stream
      // the caller passed in is only unpiped, and is the caller's to close.
      this._entryCounter = null;
      stream.unpipe(zip);
      zip.destroy();
      if (typeof source === 'string') {
        stream.destroy();
      }
    }
  }

  async *_parseEntries(zip, waitingWorkSheets) {
    for await (const entry of iterateStream(zip)) {
      let match;
      let sheetNo;
      switch (entry.path) {
        case '_rels/.rels':
          break;
        case 'xl/_rels/workbook.xml.rels':
          await this._parseRels(entry);
          break;
        case 'xl/workbook.xml':
          await this._parseWorkbook(entry);
          break;
        case 'xl/sharedStrings.xml':
          yield* this._parseSharedStrings(entry);
          break;
        case 'xl/styles.xml':
          await this._parseStyles(entry);
          break;
        default:
          if (entry.path.match(/xl\/worksheets\/sheet\d+[.]xml/)) {
            match = entry.path.match(/xl\/worksheets\/sheet(\d+)[.]xml/);
            sheetNo = match[1];
            // stream it straight from the zip once everything it refers to
            // is known, otherwise spool it to a temp file for later
            if (this.sharedStrings && this.workbookRels && this.model) {
              yield* this._parseWorksheet(
                iterateStream(this._entryStream(entry)),
                sheetNo
              );
            } else {
              // create temp file for each worksheet
              await new Promise((resolve, reject) => {
                // discardDescriptor: the file is written through its own
                // stream, so don't keep tmp's descriptor open as well (one
                // per worksheet, until the end of the read)
                const tmpOptions = {discardDescriptor: true};
                tmp.file(
                  tmpOptions,
                  (err, path, fd, tempFileCleanupCallback) => {
                    if (err) {
                      return reject(err);
                    }
                    waitingWorkSheets.push({
                      sheetNo,
                      path,
                      tempFileCleanupCallback,
                    });

                    const tempStream = fs.createWriteStream(path);
                    tempStream.on('error', reject);
                    const source = this._entryStream(entry);
                    source.on('error', error => {
                      tempStream.destroy();
                      reject(error);
                    });
                    source.pipe(tempStream);
                    return tempStream.on('finish', () => {
                      return resolve();
                    });
                  }
                );
              });
            }
          } else if (
            entry.path.match(/xl\/worksheets\/_rels\/sheet\d+[.]xml.rels/)
          ) {
            match = entry.path.match(
              /xl\/worksheets\/_rels\/sheet(\d+)[.]xml.rels/
            );
            sheetNo = match[1];
            yield* this._parseHyperlinks(
              iterateStream(this._entryStream(entry)),
              sheetNo
            );
          }
          break;
      }
      // eslint-disable-next-line no-await-in-loop
      await this._drainEntry(entry);
      this._entryCounter = null;
    }
  }

  // Reads what is left of a zip entry, so that unzipper moves on to the next
  // one. Whatever the reader skipped (an ignored part, a worksheet the caller
  // did not iterate) still counts against maxUncompressedSize, since it is
  // inflated all the same.
  _drainEntry(entry) {
    const counter =
      this._entryCounter && this._entryCounter.entry === entry
        ? this._entryCounter.counter
        : null;
    if (!counter && !this._inflateBudget && !this._readError) {
      entry.autodrain();
      return undefined;
    }
    const stream = counter || this._entryStream(entry);
    // already read to the end, or failed (its reader has the error)
    if (stream._readableState.endEmitted || stream.destroyed) {
      return undefined;
    }
    return new Promise((resolve, reject) => {
      stream.on('error', reject);
      stream.on('end', resolve);
      stream.resume();
    });
  }

  // The stream to read a zip entry from: the entry, counted against the
  // bytes left under maxUncompressedSize. `cached` is for parts the reader
  // holds in memory: those are also limited to maxCachedPartSize, as their
  // parsed form takes several times the space.
  _entryStream(entry, cached) {
    const budget = this._inflateBudget;
    const maxPartSize = cached ? this._maxCachedPartSize : Infinity;
    let partSize = 0;
    const counter = new Transform({
      transform(chunk, encoding, callback) {
        partSize += chunk.length;
        if (budget) {
          budget.remaining -= chunk.length;
        }
        if (budget && budget.remaining < 0) {
          callback(
            new Error(
              `Workbook is larger than maxUncompressedSize (${budget.max} bytes) when uncompressed`
            )
          );
        } else if (partSize > maxPartSize) {
          callback(
            new Error(
              `${entry.path} is larger than maxCachedPartSize (${maxPartSize} bytes) when uncompressed`
            )
          );
        } else {
          callback(null, chunk);
        }
      },
    });
    this._entryCounter = {entry, counter};
    if (this._readError) {
      // the zip or the input failed before this entry was read
      failStream(counter, this._readError);
      return counter;
    }
    entry.on('error', err => failStream(counter, err));
    return entry.pipe(counter);
  }

  _emitEntry(payload) {
    if (this.options.entries === 'emit') {
      this.emit('entry', payload);
    }
  }

  async _parseRels(entry) {
    const xform = new RelationshipsXform();
    this.workbookRels = await xform.parseStream(
      iterateStream(this._entryStream(entry, true))
    );
  }

  async _parseWorkbook(entry) {
    this._emitEntry({type: 'workbook'});

    const workbook = new WorkbookXform();
    await workbook.parseStream(iterateStream(this._entryStream(entry, true)));

    this.properties = workbook.map.workbookPr;
    this.model = workbook.model;
  }

  async *_parseSharedStrings(entry) {
    this._emitEntry({type: 'shared-strings'});
    switch (this.options.sharedStrings) {
      case 'cache':
        this.sharedStrings = [];
        break;
      case 'emit':
        break;
      default:
        return;
    }

    let text = null;
    let richText = [];
    let index = 0;
    let font = null;
    const cached = this.options.sharedStrings === 'cache';
    for await (const events of parseSax(
      iterateStream(this._entryStream(entry, cached))
    )) {
      for (const {eventType, value} of events) {
        if (eventType === 'opentag') {
          const node = value;
          switch (node.name) {
            case 'b':
              font = font || {};
              font.bold = true;
              break;
            case 'charset':
              font = font || {};
              font.charset = parseInt(node.attributes.charset, 10);
              break;
            case 'color':
              font = font || {};
              font.color = {};
              if (node.attributes.rgb) {
                font.color.argb = node.attributes.argb;
              }
              if (node.attributes.val) {
                font.color.argb = node.attributes.val;
              }
              if (node.attributes.theme) {
                font.color.theme = node.attributes.theme;
              }
              break;
            case 'family':
              font = font || {};
              font.family = parseInt(node.attributes.val, 10);
              break;
            case 'i':
              font = font || {};
              font.italic = true;
              break;
            case 'outline':
              font = font || {};
              font.outline = true;
              break;
            case 'rFont':
              font = font || {};
              font.name = node.value;
              break;
            case 'si':
              font = null;
              richText = [];
              text = null;
              break;
            case 'sz':
              font = font || {};
              font.size = parseInt(node.attributes.val, 10);
              break;
            case 'strike':
              break;
            case 't':
              text = null;
              break;
            case 'u':
              font = font || {};
              font.underline = true;
              break;
            case 'vertAlign':
              font = font || {};
              font.vertAlign = node.attributes.val;
              break;
          }
        } else if (eventType === 'text') {
          text = text ? text + value : value;
        } else if (eventType === 'closetag') {
          const node = value;
          switch (node.name) {
            case 'r':
              richText.push({
                font,
                text,
              });

              font = null;
              text = null;
              break;
            case 'si':
              if (this.options.sharedStrings === 'cache') {
                this.sharedStrings.push(richText.length ? {richText} : text);
              } else if (this.options.sharedStrings === 'emit') {
                yield {
                  eventType: 'shared-strings',
                  value: {
                    index: index++,
                    text: richText.length ? {richText} : text,
                  },
                };
              }

              richText = [];
              font = null;
              text = null;
              break;
          }
        }
      }
    }
  }

  async _parseStyles(entry) {
    this._emitEntry({type: 'styles'});
    if (this.options.styles === 'cache') {
      this.styles = new StyleManager();
      await this.styles.parseStream(
        iterateStream(this._entryStream(entry, true))
      );
    }
  }

  *_parseWorksheet(iterator, sheetNo) {
    this._emitEntry({type: 'worksheet', id: sheetNo});
    const worksheetReader = new WorksheetReader({
      workbook: this,
      id: sheetNo,
      iterator,
      options: this.options,
    });

    const matchingRel = (this.workbookRels || []).find(
      rel => rel.Target === `worksheets/sheet${sheetNo}.xml`
    );
    // no model if the zip has no xl/workbook.xml
    const sheets = (this.model && this.model.sheets) || [];
    const matchingSheet =
      matchingRel && sheets.find(sheet => sheet.rId === matchingRel.Id);
    if (matchingSheet) {
      worksheetReader.id = matchingSheet.id;
      worksheetReader.name = matchingSheet.name;
      worksheetReader.state = matchingSheet.state;
    }
    if (this.options.worksheets === 'emit') {
      yield {eventType: 'worksheet', value: worksheetReader};
    }
  }

  *_parseHyperlinks(iterator, sheetNo) {
    this._emitEntry({type: 'hyperlinks', id: sheetNo});
    const hyperlinksReader = new HyperlinkReader({
      workbook: this,
      id: sheetNo,
      iterator,
      options: this.options,
    });
    if (this.options.hyperlinks === 'emit') {
      yield {eventType: 'hyperlinks', value: hyperlinksReader};
    }
  }
}

// for reference - these are the valid values for options
WorkbookReader.Options = {
  worksheets: ['emit', 'ignore'],
  sharedStrings: ['cache', 'emit', 'ignore'],
  hyperlinks: ['cache', 'emit', 'ignore'],
  styles: ['cache', 'ignore'],
  entries: ['emit', 'ignore'],
};

// Default for the maxUncompressedSize option. A zip entry can expand about
// 1000x, so without a limit a small upload could fill the disk with temp
// worksheet files or memory with cached shared strings. Higher than load()'s
// 512 MiB because streamed worksheets aren't held in memory and streaming is
// meant for large files; pass a larger number or Infinity to raise it.
WorkbookReader.DEFAULT_MAX_UNCOMPRESSED_SIZE = 2 * 1024 * 1024 * 1024;

// Default for the maxCachedPartSize option: the largest uncompressed size of
// a part the reader keeps in memory (workbook.xml, its rels, styles with
// styles: 'cache', shared strings with sharedStrings: 'cache'). Parsed, such
// a part can take 20 times its size, e.g. shared strings made of empty rich
// text runs, so 2 GiB of them would exhaust the heap.
WorkbookReader.DEFAULT_MAX_CACHED_PART_SIZE = 64 * 1024 * 1024;

module.exports = WorkbookReader;
