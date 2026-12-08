(function (global) {
  var MAP = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;', '`': '&#96;' };
  function esc(value) {
    return String(value == null ? '' : value).replace(/[&<>"'`]/g, function (ch) { return MAP[ch]; });
  }
  function setText(node, value) {
    node.textContent = value == null ? '' : String(value);
    return node;
  }
  global.SafeDom = { esc: esc, setText: setText };
})(window);
