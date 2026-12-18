// Log.gs
// Per-stage timing + execution log. Logs durations, model names, paths and
// error summaries only - NEVER the API key or document text.

var REAL_AI = REAL_AI || {};

REAL_AI.Log = (function () {
  var stages = [];

  function reset() { stages = []; }

  function timed(name, fn) {
    var t0 = Date.now();
    try {
      return fn();
    } finally {
      var ms = Date.now() - t0;
      stages.push({ name: name, ms: ms });
      console.log('[timing] ' + name + ': ' + ms + 'ms');
    }
  }

  function record(name, ms) {
    stages.push({ name: name, ms: ms });
  }

  function print(label) {
    console.log(label + ' | ' + summary());
  }

  function summary() {
    return stages.map(function (s) { return s.name + '=' + s.ms + 'ms'; }).join(', ');
  }

  function totalMs() {
    var sum = 0;
    stages.forEach(function (s) { sum += s.ms; });
    return sum;
  }

  function totalSeconds() {
    return (totalMs() / 1000).toFixed(1);
  }

  return {
    reset: reset,
    timed: timed,
    record: record,
    print: print,
    summary: summary,
    totalMs: totalMs,
    totalSeconds: totalSeconds
  };
})();