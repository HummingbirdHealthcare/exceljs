module.exports = async function* iterateStream(stream) {
  const contents = [];
  const onData = data => contents.push(data);
  stream.on('data', onData);

  let resolveStreamEndedPromise;
  const streamEndedPromise = new Promise(
    resolve => (resolveStreamEndedPromise = resolve)
  );

  let ended = false;
  stream.on('end', () => {
    ended = true;
    resolveStreamEndedPromise();
  });

  let error = false;
  stream.on('error', err => {
    error = err;
    resolveStreamEndedPromise();
  });

  try {
    while (!ended || contents.length > 0) {
      if (contents.length === 0) {
        stream.resume();
        // eslint-disable-next-line no-await-in-loop
        await Promise.race([once(stream, 'data'), streamEndedPromise]);
      } else {
        stream.pause();
        const data = contents.shift();
        yield data;
      }
      if (error) throw error;
      // unzipper's Parse emits 'end' as soon as its input is consumed, while the
      // entries it parsed last can still wait in the paused stream's buffer: read
      // them (the 'data' listener above collects them) before the loop stops, or
      // they are lost, worksheets included.
      if (ended && contents.length === 0) {
        while (stream.read() !== null) {
          // collected by the 'data' listener
        }
      }
    }
  } finally {
    // when the caller stops early, stop collecting: whoever drains the rest of
    // the stream must not fill `contents` with data nobody reads
    stream.removeListener('data', onData);
  }
  resolveStreamEndedPromise();
};

function once(eventEmitter, type) {
  // TODO: Use require('events').once when node v10 is dropped
  return new Promise(resolve => {
    let fired = false;
    const handler = () => {
      if (!fired) {
        fired = true;
        eventEmitter.removeListener(type, handler);
        resolve();
      }
    };
    eventEmitter.addListener(type, handler);
  });
}
