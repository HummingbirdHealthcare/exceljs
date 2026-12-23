// Thresholds for an icon set rule written without cfvo: one per icon, evenly
// spaced percents, as Excel fills them in (3 icons: 0, 33, 67).
// The icon count is the custom icon list's length, else the leading digit of
// the set's name (3Triangles, 4Rating, 5Quarters), else 3 (3TrafficLights).
function iconCount(model) {
  if (Array.isArray(model.icons) && model.icons.length > 0) {
    return model.icons.length;
  }
  const digit = /^([345])/.exec(model.iconSet || '');
  return digit ? Number(digit[1]) : 3;
}

function iconSetCfvo(model) {
  if (Array.isArray(model.cfvo) && model.cfvo.length > 0) {
    return model.cfvo;
  }
  const count = iconCount(model);
  return Array.from({length: count}, (_, i) => ({
    type: 'percent',
    value: Math.round((i * 100) / count),
  }));
}

module.exports = iconSetCfvo;
