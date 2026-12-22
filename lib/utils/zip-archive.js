const fs = require('fs');
const events = require('events');

// zip-stream is ESM; require() of it returns the module namespace.
const zipStreamModule = require('zip-stream');

const ZipStream = zipStreamModule.default || zipStreamModule;

// Regular file permissions (0644), as archiver set by default.
const FILE_MODE = 0o644;

// A small replacement for archiver's ZipArchive, built on zip-stream (the zip
// engine archiver itself uses). zip-stream writes one entry at a time, so
// entries are queued here. Options are zip-stream's: comment, forceLocalTime,
// forceZip64, store and zlib (the same set archiver's zip format accepted).
class ZipArchive extends events.EventEmitter {
  constructor(options) {
    super();
    this._zip = new ZipStream({...options});
    this._zip.on('error', error => this._fail(error));
    this._queue = [];
    this._busy = false;
    this._finalizing = false;
    this._finalized = false;
    this._failed = false;
  }

  pipe(destination, options) {
    return this._zip.pipe(destination, options);
  }

  // source: Buffer, string or readable stream.
  append(source, data) {
    this._queue.push({source, data});
    this._next();
    return this;
  }

  // Adds the file at filepath. It is opened only when its turn comes, so many
  // queued files don't hold many file descriptors.
  file(filepath, data) {
    this._queue.push({source: () => fs.createReadStream(filepath), data});
    this._next();
    return this;
  }

  finalize() {
    this._finalizing = true;
    this._next();
  }

  _fail(error) {
    if (this._failed) return;
    this._failed = true;
    this._queue = [];
    this.emit('error', error);
  }

  _next() {
    if (this._busy || this._failed) return;
    const task = this._queue.shift();
    if (!task) {
      if (this._finalizing && !this._finalized) {
        this._finalized = true;
        this._zip.finalize();
      }
      return;
    }

    this._busy = true;
    let {source} = task;
    if (typeof source === 'function') source = source();
    if (typeof source === 'string') source = Buffer.from(source);
    if (!Buffer.isBuffer(source) && source && typeof source.on === 'function') {
      source.once('error', error => this._fail(error));
    }
    this._zip.entry(source, {mode: FILE_MODE, ...task.data}, error => {
      this._busy = false;
      if (error) {
        this._fail(error);
        return;
      }
      this._next();
    });
  }
}

module.exports = {ZipArchive};
