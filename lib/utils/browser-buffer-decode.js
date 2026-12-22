// eslint-disable-next-line node/no-unsupported-features/node-builtins
const textDecoder = typeof TextDecoder === 'undefined' ? null : new TextDecoder('utf-8');

function bufferToString(chunk) {
  if (typeof chunk === 'string') {
    return chunk;
  }
  if (textDecoder) {
    return textDecoder.decode(chunk);
  }
  return chunk.toString();
}

// Decodes a sequence of chunks, holding back the bytes of a UTF-8 character
// that is split between two chunks until the rest of it arrives.
function createTextDecoder() {
  if (typeof TextDecoder === 'undefined') {
    return {decode: bufferToString, flush: () => ''};
  }
  // eslint-disable-next-line node/no-unsupported-features/node-builtins
  const decoder = new TextDecoder('utf-8');
  return {
    decode: chunk => (typeof chunk === 'string' ? chunk : decoder.decode(chunk, {stream: true})),
    flush: () => decoder.decode(),
  };
}

exports.bufferToString = bufferToString;
exports.createTextDecoder = createTextDecoder;
