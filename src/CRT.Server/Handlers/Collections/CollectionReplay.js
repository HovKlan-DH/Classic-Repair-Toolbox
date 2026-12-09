// A DEEP CAPTURE REPLAYED ON A COLLECTION'S PAGE (owner request, 2026-12-03; server 21.1.0): what CRT's own replay does, in the browser.
//
// The page carries this text in a script of its own, allowed by its hash (CollectionReplay.cs) - so it is fixed text, plain ASCII, and
// nothing anybody typed is ever in it: a capture's recording and the view it begins with are attributes of the line over its picture that
// says the recording is being read, encoded on the page, and what a recording says is checked here before it is used, as CRT checks it.
//
// MIRRORED FROM CRT, WHICH SAYS WHY EACH IS AS IT IS - one changed there is changed here in the same session:
//   decode         CRT.Data's OscilloscopeRecording (PointCoder; CollectionReplayTests holds the numbers both go by)
//   readView       CRT.Data's RecordingView and PulseTrigger
//   Trace          DeepTrace, DeepTraceColumns, TraceMeasurements, PinReadingWords' clock
//   Player         ScopeReplayPlayer, DeepReplay, ReplayView, ScopeSteps, ZeroPosition
//   draw           VirtualScopeView, ScopePanelGeometry, VirtualScopeGeometry, TraceGlow: the colors are ScopeScreenColors'
//   the words      VirtualScopeWording, ScopeAxes, BaselineSettingWords
(function () {
  "use strict";

  var MICRO = String.fromCharCode(0xb5), UP_ARROW = String.fromCharCode(0x25b2), DOWN_ARROW = String.fromCharCode(0x25bc);

  // The screen's colors (the look "Bench", picked 2026-12-03 - its grid solid lines since 2026-12-04).
  var LEVEL_LINE_SHARE = 0.5, LEVEL_LINE_DASH = 4;
  var BACKGROUND = "#000000", GRID = "#3e464d", AXIS = "#8c959c", AXIS_TEXT = "#c3cad0", TRACE = "#ffe14a", TRIGGER = "#ff9a3c";
  var CURSOR = "#ffffff", CURSOR_BOX = "rgba(20,24,28,.94)", CURSOR_BOX_EDGE = "#59636b";

  // A part of the time selected with SHIFT and a drag - its band so much of this color, the time outside it under so much of the black - as
  // CRT's own (ScopeSelection).
  var SELECTION = "#5ab4ff", SELECTION_SHARE = 0.18, SELECTION_SHADE = 0.55;

  // A division is at most so many times as wide as high.
  var WIDEST_DIVISION = 1.35;

  // 0 V moved half a volt a step - a division where that is less - and no further than so many divisions from the middle, as CRT's own
  // (ZeroPosition).
  var ZERO_STEP = 0.5, ZERO_MOST_DIVISIONS = 16;

  // The 0 V marker: a flag saying "0V", in multiples of the volt labels' size - its back from the grid, its point, half its height - the
  // volt labels giving way within so many of it, as CRT's own (VirtualScopeGeometry.ZeroFlag).
  var ZERO_FLAG_BACK = 3.2, ZERO_FLAG_POINT = 0.8, ZERO_FLAG_HALF = 0.8, ZERO_FLAG_CLEAR = 1.4, ZERO_FLAG_TEXT = "0V";

  // The 0 V flag's shapes, its point on the grid's left edge `left` at `y` - with 0 V off the screen, an arrow up (`off` 1) or down (-1)
  // to it in its point's place - in multiples of `size` (VirtualScopeGeometry.ZeroFlag).
  function zeroFlag(y, left, size, off) {
    var back = left - ZERO_FLAG_BACK * size, shoulder = left - 1 - ZERO_FLAG_POINT * size, half = ZERO_FLAG_HALF * size;
    if (!off) return [[[back, y - half], [shoulder, y - half], [left - 1, y], [shoulder, y + half], [back, y + half]]];
    var from = shoulder + 0.12 * size, to = left - 1, tip = off > 0 ? y - 0.5 * size : y + 0.5 * size, foot = off > 0 ? y + 0.35 * size : y - 0.35 * size;
    return [[[back, y - half], [shoulder, y - half], [shoulder, y + half], [back, y + half]], [[from, foot], [(from + to) / 2, tip], [to, foot]]];
  }

  // The trigger level moved a tenth of a volt a step, as CRT's own (ScopeFormatting.TriggerLevelStepVolts).
  var LEVEL_STEP = 0.1;

  // "Trigger type"'s kinds in words, as CRT's own (VirtualScopeWording.TriggerTypes).
  var KIND_WORDS = ["Rising", "Falling", "Pulse"];

  // ---- the recording's file ---------------------------------------------------------------------

  var SIGNATURE = [0x89, 0x43, 0x52, 0x54, 0x52, 0x45, 0x43, 0x0a];
  var FORMAT_VERSION = 1;
  var MOST_HEADER_BYTES = 4096;
  var MOST_POINTS = 4000000;
  var PROBABILITY_BITS = 15;
  var ADAPT_SHIFT = 4;
  var LEAST_RANGE = 0x01000000;
  var PHASES = 4;
  var VALUES = 256;

  // Points decoded before the page is let in.
  var POINTS_AT_ONCE = 120000;

  function isNumber(value) { return typeof value === "number" && isFinite(value); }

  // What a header's numbers must be for a recording - null for none.
  function readHeader(bytes) {
    var fixed = SIGNATURE.length + 3;
    if (bytes.length < fixed) return null;
    for (var i = 0; i < SIGNATURE.length; i++) if (bytes[i] !== SIGNATURE[i]) return null;
    if (bytes[SIGNATURE.length] !== FORMAT_VERSION) return null;

    var length = bytes[SIGNATURE.length + 1] | (bytes[SIGNATURE.length + 2] << 8);
    if (length > MOST_HEADER_BYTES || bytes.length < fixed + length + 4) return null;

    var h;
    try { h = JSON.parse(new TextDecoder().decode(bytes.subarray(fixed, fixed + length))); } catch (x) { return null; }
    if (!h || typeof h !== "object") return null;

    var down = h.screenDivisionsDown || 8;
    var isOne = Number.isInteger(h.points) && h.points >= 2 && h.points <= MOST_POINTS &&
      isNumber(h.secondsPerPoint) && h.secondsPerPoint > 0 && isNumber(h.firstPointSeconds) &&
      isNumber(h.voltsPerCode) && h.voltsPerCode > 0 && isNumber(h.zeroCode) &&
      Number.isInteger(h.screenDivisions) && h.screenDivisions >= 4 && h.screenDivisions <= 30 &&
      Number.isInteger(down) && down >= 4 && down <= 30 &&
      isNumber(h.secondsPerDivision) && h.secondsPerDivision > 0 && isNumber(h.voltsPerDivision) && h.voltsPerDivision > 0 &&
      isNumber(h.channelOffset);
    if (!isOne) return null;

    // A capture the oscilloscope triggered on a pulse says which - one it says wrongly is no recording.
    var pulse = null;
    if (h.triggerPulse !== undefined && h.triggerPulse !== null) {
      pulse = typeof h.triggerPulse === "string" ? pulseOf(h.triggerPulse) : null;
      if (!pulse) return null;
    }

    return {
      points: h.points, step: h.secondsPerPoint, first: h.firstPointSeconds, voltsPerCode: h.voltsPerCode, zeroCode: h.zeroCode,
      across: h.screenDivisions, down: down, time: h.secondsPerDivision, volts: h.voltsPerDivision, offset: h.channelOffset,
      level: isNumber(h.triggerLevel) ? h.triggerLevel : null, edge: edgeOf(h.triggerSlope), pulse: pulse,
      counter: isNumber(h.counterHertz) && h.counterHertz > 0 ? h.counterHertz : null, at: fixed + length
    };
  }

  // "high<5E-07", "low>1E-06" - null for anything else (CRT.Data's PulseTrigger).
  function pulseOf(text) {
    var match = /^(high|low)\s*([<>])\s*(\S+)$/i.exec(String(text).trim()), seconds = match ? Number(match[3]) : NaN;
    return seconds >= 5e-10 && seconds <= 2 ? { high: match[1].toLowerCase() === "high", longer: match[2] === ">", seconds: seconds } : null;
  }

  function edgeOf(slope) {
    var word = String(slope || "").trim().toUpperCase();
    return word === "NEG" || word === "NEGATIVE" || word === "FALLING" ? "NEG"
      : word === "RFAL" || word === "RFALL" || word === "EITHER" ? "RFAL" : "POS";
  }

  var crcTable = null;

  function crc32(codes) {
    if (!crcTable) {
      crcTable = new Uint32Array(256);
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        crcTable[n] = c >>> 0;
      }
    }
    var crc = 0xffffffff;
    for (var i = 0; i < codes.length; i++) crc = crcTable[(crc ^ codes[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  // The points of a recording - or null for bytes that are none, or not as they were recorded.
  async function decode(bytes) {
    var header = readHeader(bytes);
    if (!header) return null;

    var end = bytes.length - 4;
    var odds = new Uint16Array(PHASES * VALUES * VALUES).fill(1 << (PROBABILITY_BITS - 1));
    var codes = new Uint8Array(header.points);
    var at = header.at + 1;
    var value = 0, range = 0xffffffff, before = 0;

    for (var s = 0; s < 4; s++) { value = ((value << 8) | (at < end ? bytes[at] : 0)) >>> 0; at++; }

    for (var from = 0; from < codes.length; from += POINTS_AT_ONCE) {
      var to = Math.min(codes.length, from + POINTS_AT_ONCE);
      for (var i = from; i < to; i++) {
        var tree = ((i % PHASES) * VALUES + before) * VALUES;
        var node = 1;
        for (var b = 0; b < 8; b++) {
          var where = tree + node;
          var odd = odds[where];
          var bound = (range >>> PROBABILITY_BITS) * odd;
          if (value < bound) {
            range = bound;
            odds[where] = odd + (((1 << PROBABILITY_BITS) - odd) >> ADAPT_SHIFT);
            node = node << 1;
          } else {
            value -= bound;
            range -= bound;
            odds[where] = odd - (odd >> ADAPT_SHIFT);
            node = (node << 1) | 1;
          }
          while (range < LEAST_RANGE) {
            range = (range << 8) >>> 0;
            value = ((value << 8) | (at < end ? bytes[at] : 0)) >>> 0;
            at++;
          }
        }
        before = codes[i] = node & 0xff;
      }
      await new Promise(function (go) { setTimeout(go, 0); });
    }

    var sum = (bytes[end] | (bytes[end + 1] << 8) | (bytes[end + 2] << 16) | (bytes[end + 3] << 24)) >>> 0;
    return crc32(codes) === sum ? new Trace(header, codes) : null;
  }

  // ---- the trace ----------------------------------------------------------------------------------

  var BLOCK = 1024, FINE = 32;

  function Trace(header, codes) {
    this.h = header;
    this.codes = codes;
    this.fineLeast = new Uint8Array(Math.ceil(codes.length / FINE));
    this.fineMost = new Uint8Array(this.fineLeast.length);
    for (var f = 0; f < this.fineLeast.length; f++) {
      var least = 255, most = 0;
      for (var i = f * FINE; i < Math.min(codes.length, (f + 1) * FINE); i++) { if (codes[i] < least) least = codes[i]; if (codes[i] > most) most = codes[i]; }
      this.fineLeast[f] = least;
      this.fineMost[f] = most;
    }
    this.blockLeast = new Uint8Array(Math.ceil(codes.length / BLOCK));
    this.blockMost = new Uint8Array(this.blockLeast.length);
    for (var b = 0; b < this.blockLeast.length; b++) {
      var lo = 255, hi = 0;
      for (var e = b * BLOCK / FINE; e < Math.min(this.fineLeast.length, (b + 1) * BLOCK / FINE); e++) { if (this.fineLeast[e] < lo) lo = this.fineLeast[e]; if (this.fineMost[e] > hi) hi = this.fineMost[e]; }
      this.blockLeast[b] = lo;
      this.blockMost[b] = hi;
    }
    this.crossings = new Map();
    this.clock = undefined;
  }

  Trace.prototype = {
    seconds: function (i) { return this.h.first + i * this.h.step; },
    index: function (seconds) { return Math.floor((seconds - this.h.first) / this.h.step + 1e-6); },
    volts: function (code) { return (code - this.h.zeroCode) * this.h.voltsPerCode; },
    last: function () { return this.seconds(this.codes.length - 1); },

    // The least and most code from `from` up to `to` - null outside the trace.
    minMax: function (from, to) {
      var i = Math.max(0, from), end = Math.min(this.codes.length, to), least = 255, most = 0;
      if (!(i < end)) return null;
      while (i < end) {
        var lo, hi;
        if (i % BLOCK === 0 && i + BLOCK <= end) { lo = this.blockLeast[i / BLOCK]; hi = this.blockMost[i / BLOCK]; i += BLOCK; }
        else if (i % FINE === 0 && i + FINE <= end) { lo = this.fineLeast[i / FINE]; hi = this.fineMost[i / FINE]; i += FINE; }
        else { lo = hi = this.codes[i]; i++; }
        if (lo < least) least = lo;
        if (hi > most) most = hi;
      }
      return [least, most];
    },

    // The line at the fractional point `at` - null outside the trace.
    codeAt: function (at) {
      if (!(at >= 0) || at > this.codes.length - 1) return null;
      var i = Math.min(Math.floor(at), this.codes.length - 2);
      return this.codes[i] + (at - i) * (this.codes[i + 1] - this.codes[i]);
    },

    // Every place it crosses `level` that way, in seconds - once it has been 0.3 of a division on the other side since.
    crossingsAt: function (level, edge) {
      var key = edge + level, kept = this.crossings.get(key);
      if (kept) return kept;

      var h = this.h, codes = this.codes, trace = this, found = [];
      var threshold = level / h.voltsPerCode + h.zeroCode;
      var hysteresis = Math.max(1, 0.3 * h.volts / h.voltsPerCode);
      var low = threshold - hysteresis, high = threshold + hysteresis;
      var rising = edge !== "NEG", falling = edge !== "POS", armedRising = false, armedFalling = false, i = 0;

      function add() {
        var before = codes[i - 1], after = codes[i];
        found.push(trace.seconds(i - 1) + (after === before ? 1 : (threshold - before) / (after - before)) * h.step);
      }

      while (i < codes.length) {
        if (i % BLOCK === 0 && i + BLOCK <= codes.length) {
          var least = this.blockLeast[i / BLOCK], most = this.blockMost[i / BLOCK];
          if ((!rising || (armedRising ? most < threshold : least > low)) && (!falling || (armedFalling ? least > threshold : most < high))) { i += BLOCK; continue; }
        }
        var code = codes[i];
        if (rising) { if (!armedRising) armedRising = code <= low; else if (code >= threshold) { add(); armedRising = false; } }
        if (falling) { if (!armedFalling) armedFalling = code >= high; else if (code <= threshold) { add(); armedFalling = false; } }
        i++;
      }
      if (rising && falling) found.sort(function (a, b) { return a - b; });
      if (this.crossings.size >= 8) this.crossings.delete(this.crossings.keys().next().value);
      this.crossings.set(key, found);
      return found;
    },

    // Every pulse at `level`: [its end, its width].
    pulsesAt: function (level, high) {
      var starts = this.crossingsAt(level, high ? "POS" : "NEG"), ends = this.crossingsAt(level, high ? "NEG" : "POS"), pulses = [], s = 0;
      for (var e = 0; e < ends.length; e++) {
        var latest = -1;
        while (s < starts.length && starts[s] < ends[e]) latest = s++;
        if (latest >= 0) pulses.push([ends[e], ends[e] - starts[latest]]);
      }
      return pulses;
    },

    // What is on screen measures - null for nothing of it; a selection's (`own`) its own frequency, not the recording's.
    measure: function (from, to, own) {
      var start = Math.max(0, from), end = Math.min(this.codes.length, to);
      if (end - start < 2) return null;

      var step = Math.max(1, Math.ceil((end - start) / 200000)), counts = new Uint32Array(256), sum = 0, count = 0;
      for (var i = start; i < end; i += step) { counts[this.codes[i]]++; sum += this.codes[i]; count++; }

      function at(fraction) { var wanted = Math.floor(count * fraction), seen = 0; for (var c = 0; c < 256; c++) { seen += counts[c]; if (seen > wanted) return c; } return 255; }

      var extremes = this.minMax(start, end), top = this.volts(at(0.95)), base = this.volts(at(0.05));
      var measured = {
        most: this.volts(extremes[1]), least: this.volts(extremes[0]), average: this.volts(sum / count), top: top, base: base,
        isSteady: top - base < 0.5, frequency: null
      };
      if (!measured.isSteady) {
        // Two rising edges of it at least, counted once past the middle by a tenth of the swing.
        var middle = (top + base) / 2, past = middle + (top - base) / 10, under = middle - (top - base) / 10;
        var isHigh = this.volts(this.codes[start]) > middle, first = null, lastEdge = 0, rises = 0, crossed = start;
        for (var p = start + step; p < end; p += step) {
          var volts = this.volts(this.codes[p]), before = this.volts(this.codes[p - step]);
          if (before <= middle && volts > middle) crossed = p - step + (middle - before) / (volts - before) * step;
          if (!isHigh && volts > past) { isHigh = true; lastEdge = crossed; if (first === null) first = crossed; rises++; }
          else if (isHigh && volts < under) isHigh = false;
        }
        if (rises >= 2 && lastEdge > first) measured.frequency = (rises - 1) / ((lastEdge - first) * this.h.step);
        if (!own && this.frequency() !== null) measured.frequency = this.frequency();
      }
      return measured;
    },

    // A regular clock's frequency, of the whole recording - the oscilloscope's own counter's where that counted this clock. Null for no clock.
    frequency: function () {
      if (this.clock !== undefined) return this.clock;
      this.clock = null;

      var counts = new Uint32Array(256), n = this.codes.length;
      for (var i = 0; i < n; i++) counts[this.codes[i]]++;
      var at = function (fraction) { var wanted = Math.floor(n * fraction), seen = 0; for (var c = 0; c < 256; c++) { seen += counts[c]; if (seen > wanted) return c; } return 255; };
      var top = this.volts(at(0.95)), base = this.volts(at(0.05));
      if (top - base < 0.5) return null;

      var edges = this.crossingsAt((top + base) / 2, "POS");
      if (edges.length <= 20) return null;

      var period = (edges[edges.length - 1] - edges[0]) / (edges.length - 1), middle = (edges.length - 1) / 2, mean = 0, along = 0, indexes = 0, squares = 0;
      for (i = 0; i < edges.length; i++) mean += edges[i] / edges.length;
      for (i = 0; i < edges.length; i++) { along += (i - middle) * (edges[i] - mean); indexes += (i - middle) * (i - middle); }
      for (i = 1; i < edges.length; i++) {
        var off = edges[i] - edges[i - 1] - period;
        if (Math.abs(off) > period * 0.25) return null;
        squares += off * off;
      }
      if (Math.sqrt(squares / (edges.length - 1)) > period * 0.03) return null;

      var own = indexes / along;
      this.clock = this.h.counter !== null && Math.abs(this.h.counter / own - 1) < 2e-4 ? this.h.counter : own;
      return this.clock;
    },

    // The duty cycle of the whole recording, so the same on every frame: the share of its time high over its whole cycles, from its first
    // rising edge to its last - above the middle between the top and the base, a point on it half, an edge counted once past the middle by
    // a tenth of the swing. Null for a steady trace, or fewer than two rising edges. CRT's own (CycleDuty.cs).
    duty: function () {
      if (this.highShare === undefined) this.highShare = this.dutyBetween(0, this.codes.length);
      return this.highShare;
    },

    // The same of the points from `from` up to `to` - a part selected.
    dutyBetween: function (from, to) {
      var codes = this.codes, lo = Math.max(0, from), n = Math.min(codes.length, to), trace = this, c, j;
      if (n - lo < 3) return null;
      var step = Math.max(1, Math.ceil((n - lo) / 200000)), counts = new Uint32Array(256), count = 0;
      for (j = lo; j < n; j += step) { counts[codes[j]]++; count++; }
      function level(fraction) { var wanted = Math.floor(count * fraction), seen = 0; for (var k = 0; k < 256; k++) { seen += counts[k]; if (seen > wanted) return trace.volts(k); } return trace.volts(255); }
      var a = level(0.95), b = level(0.05), top = Math.max(a, b), base = Math.min(a, b);
      if (top - base < 0.5) return null;

      var middle = (top + base) / 2, past = (top - base) / 10, side = new Int8Array(256), above = new Uint8Array(256);
      for (c = 0; c < 256; c++) {
        var volts = this.volts(c);
        side[c] = volts > middle + past ? 1 : volts < middle - past ? -1 : 0;
        above[c] = volts > middle ? 2 : volts === middle ? 1 : 0;
      }

      var state = 0, firstRise = -1, lastRise = -1, so = 0, atFirst = 0, atLast = 0;
      for (j = lo; j < n; j++) {
        var code = codes[j], now = side[code];
        if (now > 0 && state < 0) {
          if (firstRise < 0) { firstRise = j; atFirst = so; }
          lastRise = j;
          atLast = so;
        }
        if (now !== 0) state = now;
        so += above[code];
      }
      return lastRise > firstRise ? (atLast - atFirst) / (2 * (lastRise - firstRise)) : null;
    }
  };

  // ---- the view it is drawn by ------------------------------------------------------------------

  function captured(trace) {
    var h = trace.h;
    return { time: h.time, volts: h.volts, level: h.level, edge: h.edge, zero: 0, pulse: h.pulse, timeOffset: 0 };
  }

  function isSame(a, b) {
    return a.time === b.time && a.volts === b.volts && a.level === b.level && a.edge === b.edge && a.zero === b.zero && a.timeOffset === b.timeOffset &&
      (a.pulse === b.pulse || (a.pulse && b.pulse && a.pulse.high === b.pulse.high && a.pulse.longer === b.pulse.longer && a.pulse.seconds === b.pulse.seconds));
  }

  // "timeDiv=5E-07; voltsDiv=1; trigger=0.75; edge=falling; triggerAt=2.6E-05; offset=1E-06; zero=0.4" - null for anything else, and for none.
  function readView(text, trace) {
    var values = {}, parts = String(text || "").split(";");
    for (var i = 0; i < parts.length; i++) {
      var part = parts[i].trim();
      if (!part) continue;
      var at = part.indexOf("=");
      if (at < 0) return null;
      values[part.slice(0, at).trim().toLowerCase()] = part.slice(at + 1).trim();
    }
    function number(name) { return values[name] === undefined || values[name] === "" ? null : Number(values[name]); }

    var time = number("timediv"), volts = number("voltsdiv"), level = number("trigger"), moment = number("triggerat") || 0, zero = number("zero") || 0, pulse = null;
    var shift = number("offset") || 0;
    if (!(time >= 1e-13 && time <= 1e4) || !(volts >= 1e-6 && volts <= 1e6)) return null;
    if (level !== null && !(Math.abs(level) <= 1e6)) return null;
    if (!(Math.abs(moment) <= 1e5) || !(Math.abs(shift) <= 1e5) || !(Math.abs(zero) <= 100)) return null;

    if (values.pulse !== undefined) {
      pulse = pulseOf(values.pulse);
      if (!pulse) return null;
    }

    // A link to a view (CollectionViewLinks) carries the part of its time selected too.
    var from = number("selectfrom"), to = number("selectto"), selection = null;
    if (from !== null && to !== null && isNumber(from) && isNumber(to) && from < to && Math.abs(from) <= 1e5 && Math.abs(to) <= 1e5) selection = { from: from, to: to };
    return { view: { time: time, volts: volts, level: level, edge: values.edge ? edgeOf(values.edge) : trace.h.edge, zero: zero, pulse: pulse, timeOffset: shift }, moment: moment, selection: selection };
  }

  // The view as RecordingView writes it - and the part of its time selected - for a link to it (CollectionViewLinks.Canonical reads it).
  function viewTextOf(view, moment, selection) {
    var parts = ["timeDiv=" + view.time, "voltsDiv=" + view.volts];
    if (view.level !== null) parts.push("trigger=" + view.level);
    parts.push("edge=" + (view.edge === "NEG" ? "falling" : view.edge === "RFAL" ? "either" : "rising"));
    if (view.pulse) parts.push("pulse=" + (view.pulse.high ? "high" : "low") + (view.pulse.longer ? ">" : "<") + view.pulse.seconds);
    parts.push("triggerAt=" + moment);
    if (view.timeOffset) parts.push("offset=" + view.timeOffset);
    parts.push("zero=" + view.zero);
    if (selection) parts.push("selectFrom=" + selection.from, "selectTo=" + selection.to);
    return parts.join("; ");
  }

  // The 1-2-5 steps every oscilloscope has.
  function steps(from, to) {
    var all = [];
    for (var decade = from; decade <= to; decade++) [1, 2, 5].forEach(function (s) { if (decade < to || s === 1) all.push(Number(s + "e" + decade)); });
    return all;
  }

  var TIMES = steps(-9, 3), VOLTS = steps(-3, 2), WIDTHS = [];
  for (var d = -9; d < 0; d++) [1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 8].forEach(function (s) { WIDTHS.push(Number(s + "e" + d)); });
  WIDTHS.push(1);

  function next(list, from, up) {
    var onwards = list.filter(function (v) { return Math.abs(v - from) > 1e-6 * Math.abs(from) && (up ? v > from : v < from); });
    return onwards.length === 0 ? from : up ? Math.min.apply(null, onwards) : Math.max.apply(null, onwards);
  }

  function offsetOf(trace, view) { return trace.h.offset * view.volts / trace.h.volts + view.zero * view.volts; }

  // The middle of a screen `half` seconds either side of it, from the trigger at `moment`, where it shows as much of the recording as it can:
  // all of it where the recording is narrower, else nothing past its ends.
  function keptShift(trace, shift, half, moment) {
    var from = trace.seconds(0) - moment, to = trace.last() - moment;
    return to - from <= 2 * half ? Math.max(to - half, Math.min(from + half, shift)) : Math.max(from + half, Math.min(to - half, shift));
  }

  // The view after `what` ("level", "time", "volts", "zero", "width") is turned a step up or down.
  function turned(trace, view, what, up) {
    var v = Object.assign({}, view), offset = offsetOf(trace, view);
    if (what === "time") v.time = next(TIMES, view.time, up);
    else if (what === "volts") v.volts = next(VOLTS, view.volts, up);
    else if (what === "width" && view.pulse) v.pulse = Object.assign({}, view.pulse, { seconds: next(WIDTHS, view.pulse.seconds, up) });
    else if (what === "level" && view.level !== null) {
      // In whole steps, written as 0.3 and never 0.30000000000000004 (ScopeFormatting.TriggerSteps).
      var at = view.level / LEVEL_STEP, near = Math.abs(at - Math.round(at)) <= 1e-6 ? Math.round(at) + (up ? 1 : -1) : up ? Math.ceil(at) : Math.floor(at), reach = 5 * view.volts;
      var inSteps = function (n) { return Number((n * LEVEL_STEP).toFixed(6)); };
      v.level = up
        ? Math.max(view.level, Math.min(inSteps(near), inSteps(Math.floor((reach - offset) / LEVEL_STEP))))
        : Math.min(view.level, Math.max(inSteps(near), inSteps(Math.ceil((-reach - offset) / LEVEL_STEP))));
    } else if (what === "zero") {
      var step = Math.min(ZERO_STEP, view.volts), of = offset / step;
      var begin = Math.abs(of - Math.round(of)) < 1e-6 ? Math.round(of) : up ? Math.floor(of) : Math.ceil(of), most = ZERO_MOST_DIVISIONS * view.volts;
      v.zero = view.zero + (Math.max(-most, Math.min(most, (begin + (up ? 1 : -1)) * step)) - offset) / view.volts;
    }
    return v;
  }

  // ---- the words ----------------------------------------------------------------------------------

  function trimmed(value, decimals) {
    var text = value.toFixed(decimals);
    if (text.indexOf(".") >= 0) text = text.replace(/0+$/, "").replace(/\.$/, "");
    return text === "-0" ? "0" : text;
  }

  var HAIR = 1 - 1e-9;

  function inUnits(value, units) {
    for (var i = 0; i < units.length; i++) if (value >= units[i][0] * HAIR || i === units.length - 1) return trimmed(value / units[i][0], 3) + units[i][1];
  }

  function timeText(seconds) {
    var digit = Math.pow(10, Math.floor(Math.log10(seconds)) - 2);
    return inUnits(Math.round(seconds / digit) * digit, [[1, "s"], [1e-3, "ms"], [1e-6, MICRO + "s"], [1e-9, "ns"]]);
  }

  function voltsDivText(volts) { return inUnits(volts, [[1, "V"], [1e-3, "mV"]]); }
  function levelText(volts) { return volts === null ? "-" : trimmed(volts, 3) + "V"; }
  function zeroText(volts) { return trimmed(volts, 2) + "V"; }

  function voltsText(volts) {
    var magnitude = Math.abs(volts);
    if (magnitude < 1e-9) return "0V";
    var scale = magnitude >= 1 ? 1 : magnitude >= 1e-3 ? 1e-3 : 1e-6, value = volts / scale;
    return trimmed(value, Math.min(6, Math.max(0, 2 - Math.floor(Math.log10(Math.abs(value)))))) + (scale === 1 ? "V" : scale === 1e-3 ? "mV" : MICRO + "V");
  }

  function frequencyText(hertz) {
    hertz = Number(hertz.toExponential(5));
    var scale = hertz >= 1e6 ? 1e6 : hertz >= 1e3 ? 1e3 : 1, value = hertz / scale, whole = value >= 100 ? 3 : value >= 10 ? 2 : 1;
    return value.toFixed(6 - whole) + " " + (scale === 1e6 ? "MHz" : scale === 1e3 ? "kHz" : "Hz");
  }

  function durationText(seconds) {
    return seconds >= 1 ? trimmed(seconds, 2) + " s" : seconds >= 1e-3 ? trimmed(seconds * 1e3, 2) + " ms" : seconds >= 1e-6 ? trimmed(seconds * 1e6, 2) + " " + MICRO + "s" : trimmed(seconds * 1e9, 2) + " ns";
  }

  function unitOf(most) {
    return most >= HAIR ? [1, "s"] : most >= 1e-3 * HAIR ? [1e-3, "ms"] : most >= 1e-6 * HAIR ? [1e-6, MICRO + "s"] : [1e-9, "ns"];
  }

  function axisText(value, per, scale, unit) {
    var decimals = Math.max(0, Math.min(9, Math.ceil(-Math.log10(per / scale / 10) - 1e-9)));
    return trimmed(value / scale, decimals) + unit;
  }

  // Where the pointer stands, and how finely what it reads is said: the 1-2-5 step at or over a fiftieth of a division (ScopeSnap.Fine).
  function fine(per) {
    if (!(per > 0) || !isFinite(per)) return 0;
    var wanted = per / 50, decade = Math.pow(10, Math.floor(Math.log10(wanted))), steps = [1, 2, 5, 10];
    for (var i = 0; i < steps.length; i++) if (steps[i] * decade >= wanted * HAIR) return Number((steps[i] * decade).toPrecision(12));
    return 0;
  }

  function digitsOf(step) { return step > 0 ? Math.max(0, Math.min(9, Math.ceil(-Math.log10(step) - 1e-9))) : 0; }

  // A moment as finely as the crosshair stands (VirtualScopeWording.MomentText): "350us", "-7.00us", "3.25us".
  function momentText(seconds, per) {
    var u = unitOf(Math.max(Math.abs(seconds), per)), decimals = digitsOf(fine(per) / u[0]), value = Number((seconds / u[0]).toFixed(decimals));
    return (value === 0 ? 0 : value).toFixed(decimals) + u[1];
  }

  // Volts as finely as the crosshair stands (ScopeSnap.VoltsText): "3.82V", "-0.90V", "125mV".
  function cursorVoltsText(volts, per) {
    var step = fine(per), snapped = Math.round(volts / step) * step;
    if (Math.abs(snapped) < step / 2) snapped = 0;
    return step >= 0.01 * HAIR ? snapped.toFixed(digitsOf(step)) + "V" : (snapped * 1000).toFixed(digitsOf(step * 1000)) + "mV";
  }

  // ---- the replay ---------------------------------------------------------------------------------

  var FRAME_MS = 40, MOST_FRAMES = 250;

  // `still`: why it stands still, "" while it plays.
  function framesFor(trace, view) {
    if (view.level === null) return { moments: [], triggers: 0, still: "the trigger level is not known, so it is not replayed" };
    var all = triggersOf(trace, view);
    if (all.length === 0) {
      return {
        moments: [], triggers: 0,
        still: view.pulse && trace.crossingsAt(view.level, "POS").length > 0
          ? "no " + (view.pulse.high ? "high" : "low") + " pulse is " + (view.pulse.longer ? "longer" : "shorter") + " than " + timeText(view.pulse.seconds)
          : "nothing crosses the trigger level of " + levelText(view.level) + ": turn it to replay it"
      };
    }
    var half = view.time * trace.h.across / 2, first = trace.seconds(0), last = trace.last();
    if (2 * half >= last - first) return { moments: [], triggers: 0, still: "all of it is on the screen: a shorter time per division replays it" };

    var inside = all.filter(function (m) { return m + view.timeOffset >= first + half && m + view.timeOffset <= last - half; });
    if (inside.length === 0) return { moments: [], triggers: 0, still: "no trigger has a whole screen of it round it: a shorter time per division replays it" };

    var count = Math.min(inside.length, MOST_FRAMES), moments = [];
    for (var k = 0; k < count; k++) moments.push(inside[Math.floor(k * inside.length / count)]);
    return { moments: moments, triggers: inside.length, still: "" };
  }

  function triggersOf(trace, view) {
    if (view.level === null) return [];
    if (!view.pulse) return trace.crossingsAt(view.level, view.edge);
    return trace.pulsesAt(view.level, view.pulse.high)
      .filter(function (p) { return view.pulse.longer ? p[1] > view.pulse.seconds : p[1] < view.pulse.seconds; })
      .map(function (p) { return p[0]; });
  }

  function nearest(list, to) {
    var best = 0;
    for (var i = 1; i < list.length; i++) if (Math.abs(list[i] - to) < Math.abs(list[best] - to)) best = i;
    return best;
  }

  function Player(host, trace, viewText) {
    this.trace = trace;
    this.frame = 0;
    this.held = null;
    this.isDragged = false;
    this.isPaused = false;
    this.cursor = null;
    this.selection = null;
    this.readAt = 0;
    this.start = readView(viewText, trace);
    this.build(host);
    if (this.start) {
      this.view = this.start.view;
      this.held = this.start.moment;
      this.selection = this.start.selection;
      this.frames = { moments: [] };
      this.follow(true);
    } else this.asCaptured();

    var player = this;
    this.timer = setInterval(function () { player.tick(); }, FRAME_MS);
    this.resized = new ResizeObserver(function () { player.draw(); });
    this.resized.observe(this.canvas);
  }

  Player.prototype = {
    moment: function () { return this.held !== null ? this.held : this.frames.moments.length > this.frame ? this.frames.moments[this.frame] : 0; },

    asCaptured: function () {
      this.view = captured(this.trace);
      this.frames = { moments: [] };
      this.frame = 0;
      this.held = null;
      this.follow(false);
    },

    // The trigger back in the middle of the screen, all else as it is (ScopePlayer.CenterOnTrigger) - a double-click.
    centre: function () {
      this.view = Object.assign({}, this.view, { timeOffset: 0 });
      this.follow(false);
    },

    follow: function (holds) {
      var shown = this.moment();
      this.frames = framesFor(this.trace, this.view);
      this.frame = this.frames.moments.length > 0 ? nearest(this.frames.moments, shown) : 0;
      this.held = holds ? shown : null;
      this.readAt = 0;
      this.say();
      this.draw();
    },

    turn: function (what, up) {
      var view = turned(this.trace, this.view, what, up);
      if (isSame(view, this.view)) return;
      var holds = this.isPaused && view.level === this.view.level && !(what === "time" && up) && what !== "width";
      this.view = view;
      this.follow(holds);
    },

    // Zoomed where the pointer is, `pointed` divisions right of the middle - what is under it staying there, the trigger off the middle and
    // maybe off the screen, a tenth of a division at a time: in as far as 12 points across, out until all of it is there.
    zoom: function (longer, pointed) {
      var whole = this.trace.last() - this.trace.seconds(0), time = next(TIMES, this.view.time, longer);
      if (longer ? this.view.time * this.trace.h.across >= whole : time * this.trace.h.across < 12 * this.trace.h.step) return;
      if (time === this.view.time) return;
      var step = time / 10, shift = Math.round((this.view.timeOffset + (pointed || 0) * (this.view.time - time)) / step) * step;
      this.view = Object.assign({}, this.view, { time: time, timeOffset: keptShift(this.trace, shift, time * this.trace.h.across / 2, this.moment()) });
      this.follow(true);
    },

    // Moved so that the middle of the screen is `shift` from the trigger: the trace, its trigger and its times together, as a stopped
    // oscilloscope's horizontal position - a tenth of a division at a time, kept as a zoom is (ReplayView.MovedTo).
    move: function (shift) {
      var step = this.view.time / 10, moment = this.moment();
      this.held = moment;
      this.view = Object.assign({}, this.view, { timeOffset: keptShift(this.trace, Math.round(shift / step) * step, this.view.time * this.trace.h.across / 2, moment) });
      this.draw();
    },

    // The moment at `x` pixels across the canvas, from the trigger - at the grid's edge beside it.
    secondsAt: function (x) {
      var grid = this.grid;
      return this.view.timeOffset + (Math.max(grid.x, Math.min(grid.x + grid.w, x)) - grid.x - grid.w / 2) / grid.division * this.view.time;
    },

    // A part of the time selected with SHIFT and a drag, from one moment to another either way round, each where the crosshair stands -
    // null where the two are one (ScopeSelection.Between).
    select: function (one, other) {
      var step = fine(this.view.time), a = Math.round(one / step) * step, b = Math.round(other / step) * step;
      this.selection = Math.abs(a - b) < step / 2 ? null : { from: Math.min(a, b), to: Math.max(a, b) };
      this.readAt = 0;
      this.draw();
    },

    // Where the pointer is, in divisions right of the middle of the screen.
    pointedAt: function (e) {
      var grid = this.grid, box = this.canvas.getBoundingClientRect(), half = this.trace.h.across / 2;
      return grid ? Math.max(-half, Math.min(half, (e.clientX - box.left - grid.x - grid.w / 2) / grid.division)) : 0;
    },

    triggerOn: function (edge, pulse) {
      this.view = Object.assign({}, this.view, { edge: edge, pulse: pulse });
      this.follow(false);
    },

    // The view as a link to it keeps it (CollectionViewLinks): the moment shown and the part of its time selected with it.
    viewText: function () { return viewTextOf(this.view, this.moment(), this.selection); },

    // The trigger level's or 0V's marker dragged `pixels` up from where the drag began, on the view `from` it began with - a step at a
    // time, as its control turns it, so it goes no further than the control can (owner request, 2026-12-08: "drag the trigger level and
    // the 0V position up and down with the mouse, like in CRT's virtual oscilloscope"). Its triggers are looked for again once let go of.
    dragMark: function (mark, from, pixels) {
      var step = mark === "level" ? LEVEL_STEP : Math.min(ZERO_STEP, from.volts), per = Math.max(0.5, this.grid.high * step / from.volts);
      var count = Math.min(2000, Math.round(Math.abs(pixels) / per)), view = from;
      for (var i = 0; i < count; i++) {
        var once = turned(this.trace, view, mark, pixels > 0);
        if (isSame(once, view)) break;
        view = once;
      }
      if (isSame(view, this.view)) return;
      this.view = view;
      this.say();
      this.draw();
    },

    // The marker at `x`, `y` on the canvas - "level" (its arrow at the grid's right edge, and its words), "zero" (its flag at the left), or
    // null.
    markAt: function (x, y) {
      var m = this.marks;
      if (!m) return null;
      if (m.level !== null && x >= m.levelFrom && Math.abs(y - m.level) <= m.reach) return "level";
      if (x >= m.zeroFrom && x <= m.zeroTo && Math.abs(y - m.zero) <= m.zeroReach) return "zero";
      return null;
    },

    // A few words in place of what the line under the screen says, for a moment.
    note: function (words) {
      var player = this;
      this.line.textContent = words;
      clearTimeout(this.noteTimer);
      this.noteTimer = setTimeout(function () { player.say(); }, 5000);
    },

    pause: function (pause) { this.isPaused = pause; this.say(); },

    tick: function () {
      if (this.isPaused || this.isDragged || this.frames.moments.length < 2 || document.hidden) return;
      if (this.held !== null) { this.frame = nearest(this.frames.moments, this.held); this.held = null; }
      this.frame = (this.frame + 1) % this.frames.moments.length;
      this.draw();
    },

    end: function () {
      clearInterval(this.timer);
      clearTimeout(this.noteTimer);
      this.resized.disconnect();
      this.root.remove();
    },

    // ---- its controls -----------------------------------------------------------------------------

    build: function (host) {
      var player = this;

      function make(tag, name, text, into) {
        var element = document.createElement(tag);
        if (name) element.className = name;
        if (text) element.textContent = text;
        if (into) into.appendChild(element);
        return element;
      }

      // A kind of trigger as an oscilloscope draws it, in a box 14 wide and 10 high (VirtualScopeGeometry.TriggerSlope).
      function drawKind(canvas, points) {
        var scale = window.devicePixelRatio || 1, c = canvas.getContext("2d");
        canvas.width = Math.round(18 * scale);
        canvas.height = Math.round(14 * scale);
        c.setTransform(scale, 0, 0, scale, 0, 0);
        c.strokeStyle = TRIGGER;
        c.lineWidth = 1.8;
        c.lineJoin = "round";
        c.beginPath();
        points.forEach(function (p, i) { if (i === 0) c.moveTo(2 + p[0], 2 + p[1]); else c.lineTo(2 + p[0], 2 + p[1]); });
        c.stroke();
      }

      function button(text, into, press, title) {
        var b = make("button", "scope-btn", text, into);
        b.type = "button";
        if (title) b.title = title;
        b.addEventListener("click", press);
        return b;
      }

      // The controls over the graph, the readings under it.
      this.root = make("div", "scope");
      var panel = make("div", "scope-controls", "", this.root);
      this.canvas = make("canvas", "scope-screen", "", this.root);
      this.canvas.tabIndex = 0;
      this.canvas.title = "Scroll to zoom, drag to move, drag the trigger level or 0V marker up or down, Shift+drag to select, click to pause or play";
      this.halo = document.createElement("canvas");
      this.values = {};
      this.kinds = [];

      // In CRT's order (VirtualScopeWording.ControlNames) - "Trigger type" three kinds to pick, drawn as an oscilloscope draws them, and the
      // word for the one picked (VirtualScopeWording.TriggerTypes).
      [["time", "T/DIV"], ["volts", "V/DIV"], ["level", "Trigger level"], ["kind", "Trigger type"], ["zero", "0V position"]].forEach(function (control) {
        if (control[0] === "kind") {
          var kinds = make("div", "scope-kinds", "", panel);
          var label = make("span", "scope-kind-label", "", kinds);
          make("span", "scope-name", control[1], label);
          player.kindWord = make("b", "scope-kind-word", "-", label);
          [[KIND_WORDS[0], [[0, 10], [7, 10], [7, 0], [14, 0]]], [KIND_WORDS[1], [[0, 0], [7, 0], [7, 10], [14, 10]]],
            [KIND_WORDS[2], [[0, 10], [4, 10], [4, 0], [10, 0], [10, 10], [14, 10]]]].forEach(function (kind, i) {
            var b = button("", kinds, function () { player.pickKind(i); }, kind[0]);
            b.className = "scope-kind";
            b.setAttribute("aria-label", kind[0]);
            drawKind(make("canvas", "", "", b), kind[1]);
            player.kinds.push(b);
          });
          kinds.addEventListener("wheel", function (e) {
            player.wheel(e, function (up) { var now = player.kind(); player.pickKind(now < 0 ? (up ? 0 : 2) : (now + (up ? 1 : 2)) % 3); });
          }, { passive: false });
          return;
        }
        // Its name and value, and an arrow up over an arrow down at its right, as CRT's (owner request, 2026-12-08: "vertically stacked
        // like in CRT, as up/down arrows" - a "-" and a "+" either side until then).
        var box = make("div", "scope-ctl scope-" + control[0], "", panel);
        var middle = make("div", "scope-ctl-mid", "", box);
        make("span", "scope-name", control[1], middle);
        player.values[control[0]] = make("b", "", "", middle);
        var arrows = make("div", "scope-arrows", "", box);
        [[UP_ARROW, true, " up"], [DOWN_ARROW, false, " down"]].forEach(function (way) {
          button(way[0], arrows, function () { player.turn(control[0], way[1]); }, control[1] + way[2]).setAttribute("aria-label", control[1] + way[2]);
        });
        box.addEventListener("wheel", function (e) { player.wheel(e, function (up) { player.turn(control[0], up); }); }, { passive: false });
      });

      var readings = this.readings = make("dl", "scope-read", "", this.root);
      ["Vpp", "Vmax", "Vavg", "Vmin", "Duty", "Frequency"].forEach(function (name) {
        var cell = make("div", "", "", readings);
        make("dt", "", name, cell);
        player.values[name] = make("dd", "", "-", cell);
      });

      // The pulse triggered on, there only while one is (PulsePicker): high or low, shorter or longer than, and the width.
      var bar = make("div", "scope-bar", "", this.root);
      this.width = make("span", "scope-width", "", bar);
      make("span", "scope-name", "Pulse", this.width);
      this.pulseParts = {
        high: button("High", this.width, function () { player.pickPulse({ high: true }); }),
        low: button("Low", this.width, function () { player.pickPulse({ high: false }); }),
        shorter: button("shorter", this.width, function () { player.pickPulse({ longer: false }); }),
        longer: button("longer", this.width, function () { player.pickPulse({ longer: true }); })
      };
      make("span", "scope-name", "than", this.width);
      button("-", this.width, function () { player.turn("width", false); }, "A shorter time");
      this.values.width = make("b", "", "", this.width);
      button("+", this.width, function () { player.turn("width", true); }, "A longer time");
      this.width.addEventListener("wheel", function (e) { player.wheel(e, function (up) { player.turn("width", up); }); }, { passive: false });

      this.line = make("span", "scope-line", "", bar);
      this.pauseButton = button("Pause", bar, function () { player.pause(!player.isPaused); });
      button("As captured", bar, function () { player.asCaptured(); });

      // The replay IS the capture seen large (owner request, 2026-12-06: "it should show the same interactive virtual oscilloscope"), so it
      // covers the areas of the picture that go back and on - here they are buttons, going where those go (the arrow keys too, Esc closing).
      [[".zone-left", "Previous image"], [".zone-right", "Next image"]].forEach(function (way) {
        var link = host.querySelector(way[0]);
        if (link) button(way[1], bar, function () { location.replace(link.getAttribute("href")); });
      });

      // Nothing of it turns to another capture.
      this.root.addEventListener("wheel", function (e) { e.stopPropagation(); e.preventDefault(); }, { passive: false });
      this.canvas.addEventListener("wheel", function (e) { player.wheel(e, function (up) { player.zoom(!up, player.pointedAt(e)); }); }, { passive: false });
      this.pointer();
      host.appendChild(this.root);
    },

    wheel: function (e, turn) {
      e.preventDefault();
      e.stopPropagation();
      if (e.deltaY === 0) return;
      var d = e.deltaY * (e.deltaMode === 1 ? 33 : e.deltaMode === 2 ? 600 : 1), now = Date.now();
      if (Math.abs(d) >= 50) { turn(d < 0); this.sum = 0; return; }
      if (now - (this.wheelAt || 0) > 300) this.sum = 0;
      this.wheelAt = now;
      this.sum = (this.sum || 0) + d;
      if (Math.abs(this.sum) >= 120) { turn(this.sum < 0); this.sum = 0; }
    },

    // A kind of trigger picked in "Trigger type": a rising edge, a falling one, or a pulse - the one it was, or the one it starts with
    // (ScopeReplayPlayer.PickTriggerType).
    pickKind: function (kind) {
      if (kind === 0) this.triggerOn("POS", null);
      else if (kind === 1) this.triggerOn("NEG", null);
      else this.triggerOn(this.view.edge, this.view.pulse || this.pulseToStartWith(true));
    },

    // The kind shown: 0, 1 or 2 - and -1 for another, a capture triggered on either edge.
    kind: function () { return this.view.pulse ? 2 : this.view.edge === "POS" ? 0 : this.view.edge === "NEG" ? 1 : -1; },

    // The pulse the other way up - its width kept - or longer or shorter than it is.
    pickPulse: function (pulse) { if (this.view.pulse) this.triggerOn(this.view.edge, Object.assign({}, this.view.pulse, pulse)); },

    // The step over the shortest pulse there is - the glitches, where there are any (DeepReplay.PulseToStartWith).
    pulseToStartWith: function (high) {
      if (this.view.level === null) return { high: high, longer: false, seconds: 1e-6 };
      var least = this.trace.pulsesAt(this.view.level, high).reduce(function (most, p) { return Math.min(most, p[1]); }, Infinity);
      return { high: high, longer: false, seconds: next(WIDTHS, isFinite(least) ? least : 1e-6, true) };
    },

    pointer: function () {
      var player = this, canvas = this.canvas, down = null;

      canvas.addEventListener("pointerdown", function (e) {
        if (e.button !== 0 && e.button !== 2 && e.button !== 1) return;
        var box = canvas.getBoundingClientRect(), x = e.clientX - box.left, y = e.clientY - box.top, grid = player.grid;

        // A marker taken, its trace held still while it moves.
        var mark = e.button === 0 && !e.shiftKey ? player.markAt(x, y) : null;
        if (mark) {
          down = { mark: mark, y: e.clientY, view: player.view, moved: false, button: 0, from: null };
          player.held = player.moment();
          player.isDragged = true;
          canvas.setPointerCapture(e.pointerId);
          return;
        }
        var selects = e.button === 0 && e.shiftKey && grid && x >= grid.x && x <= grid.x + grid.w && y >= grid.y && y <= grid.y + grid.h;
        down = { x: e.clientX, shift: player.view.timeOffset, moved: false, button: e.button, from: selects ? player.secondsAt(x) : null };
        canvas.setPointerCapture(e.pointerId);
      });
      canvas.addEventListener("pointermove", function (e) {
        var box = canvas.getBoundingClientRect();
        player.cursor = { x: e.clientX - box.left, y: e.clientY - box.top };
        if (down && down.mark) {
          if (!down.moved && Math.abs(e.clientY - down.y) < 3) return;
          down.moved = true;
          player.dragMark(down.mark, down.view, down.y - e.clientY);
          return;
        }
        canvas.classList.toggle("grab", !down && !!player.markAt(player.cursor.x, player.cursor.y));
        if (down && down.from !== null) {
          if (!down.moved && Math.abs(e.clientX - down.x) < 4) { player.draw(); return; }
          down.moved = true;
          player.select(down.from, player.secondsAt(e.clientX - box.left));
          return;
        }
        if (down) {
          var moved = e.clientX - down.x;
          if (!down.moved && Math.abs(moved) < 4) return;
          down.moved = player.isDragged = true;
          player.move(down.shift - moved / player.grid.division * player.view.time);
        }
        player.draw();
      });
      function up(e) {
        if (!down) return;
        var was = down;
        down = null;
        player.isDragged = false;

        // A marker let go of: its replay goes on from where it stood - held, paused, while the trigger level is as it was.
        if (was.mark) {
          player.clicks = 0;
          if (was.moved) player.follow(player.isPaused && player.view.level === was.view.level);
          return;
        }

        // A double-click is two plain clicks - a browser counts a drag as one too, and a second drag would put it back as captured.
        player.clicks = was.moved || was.from !== null ? 0 : (player.clicks || 0) + 1;
        if (was.from !== null) { if (!was.moved) { player.selection = null; player.readAt = 0; player.draw(); } }
        else if (was.moved) player.follow(true);
        else if (e.type === "pointerup" && was.button === 0) player.pause(!player.isPaused);
      }
      canvas.addEventListener("pointerup", up);
      canvas.addEventListener("pointercancel", up);
      canvas.addEventListener("pointerleave", function () { player.cursor = null; player.draw(); });
      canvas.addEventListener("dblclick", function () { if (player.clicks >= 2) { player.clicks = 0; player.centre(); } });
      canvas.addEventListener("contextmenu", function (e) { e.preventDefault(); });
    },

    key: function (e) {
      var turn = { ArrowUp: ["level", true], ArrowDown: ["level", false] }[e.key];
      if (turn) this.turn(turn[0], turn[1]);
      else if (e.key === "+") this.zoom(false);
      else if (e.key === "-") this.zoom(true);
      else if (e.key === " " && (!e.target.closest || !e.target.closest("button,select"))) this.pause(!this.isPaused);
      else return false;
      return true;
    },

    say: function () {
      var v = this.view;
      this.values.level.textContent = levelText(v.level);
      this.values.time.textContent = timeText(v.time);
      this.values.volts.textContent = voltsDivText(v.volts);
      this.values.zero.textContent = zeroText(offsetOf(this.trace, v));
      var kind = this.kind(), parts = this.pulseParts;
      this.kindWord.textContent = KIND_WORDS[kind] || "-";
      this.kinds.forEach(function (b, i) { b.classList.toggle("on", i === kind); b.setAttribute("aria-pressed", i === kind ? "true" : "false"); });
      this.width.hidden = !v.pulse;
      if (v.pulse) {
        this.values.width.textContent = timeText(v.pulse.seconds);
        parts.high.classList.toggle("on", v.pulse.high);
        parts.low.classList.toggle("on", !v.pulse.high);
        parts.shorter.classList.toggle("on", !v.pulse.longer);
        parts.longer.classList.toggle("on", v.pulse.longer);
      }
      this.pauseButton.textContent = this.isPaused ? "Play" : "Pause";

      var f = this.frames, h = this.trace.h, count = function (n) { return n.toLocaleString("en-US"); };
      this.line.textContent = durationText(h.points * h.step) + " recorded - " + (f.still ? f.still
        : f.moments.length < f.triggers ? "replaying " + count(f.moments.length) + " of its " + count(f.triggers) + " triggers"
        : f.triggers === 1 ? "replaying its one trigger" : "replaying its " + count(f.triggers) + " triggers");
    },

    // ---- its screen -------------------------------------------------------------------------------

    draw: function () {
      var box = this.canvas.getBoundingClientRect(), scale = window.devicePixelRatio || 1, width = Math.round(box.width * scale), height = Math.round(box.height * scale);
      if (width < 40 || height < 40) return;
      if (this.canvas.width !== width || this.canvas.height !== height) { this.canvas.width = width; this.canvas.height = height; }

      var c = this.canvas.getContext("2d"), trace = this.trace, h = trace.h, v = this.view, unit = Math.max(0.6, Math.min(1.5, box.width / 900)), text = Math.round(13 * Math.max(0.85, Math.min(1.15, unit)));
      var offset = offsetOf(trace, v), moment = this.moment();
      c.setTransform(scale, 0, 0, scale, 0, 0);
      c.fillStyle = BACKGROUND;
      c.fillRect(0, 0, box.width, box.height);

      // The largest grid with room for what stands round it: of square divisions, or wider ones where the room is.
      var left = 64 * unit, top = 26 * unit, room = { w: box.width - 128 * unit, h: box.height - 26 * unit - 34 * unit };
      var high = Math.min(room.w / h.across, room.h / h.down), division = Math.min(room.w / h.across, high * WIDEST_DIVISION);
      var grid = { w: division * h.across, h: high * h.down, division: division, high: high };
      grid.x = Math.round(left + (room.w - grid.w) / 2);
      grid.y = Math.round(top + (room.h - grid.h) / 2);
      this.grid = grid;

      var middleX = grid.x + grid.w / 2, middleY = grid.y + grid.h / 2;
      function yOf(volts) { return middleY - (volts + offset) / v.volts * high; }
      function line(x1, y1, x2, y2, color, wide) { c.strokeStyle = color; c.lineWidth = wide || 1; c.beginPath(); c.moveTo(x1, y1); c.lineTo(x2, y2); c.stroke(); }
      function pixel(at) { return Math.floor(at) + 0.5; }
      function inside(y) { return y >= grid.y - 0.5 && y <= grid.y + grid.h + 0.5; }

      // A discreet line between every two divisions, a pixel of the screen wide (VirtualScopeGeometry.GridLines) - and the frame and the two
      // axes as lines, marked every fifth of a division.
      var i, zeroY = yOf(0);
      function onPixel(at) { return Math.floor(at * scale) / scale + 0.5 / scale; }
      for (i = 1; i < h.across; i++) line(onPixel(grid.x + i * division), grid.y, onPixel(grid.x + i * division), grid.y + grid.h, GRID, 1 / scale);
      for (i = 1; i < h.down; i++) line(grid.x, onPixel(grid.y + i * high), grid.x + grid.w, onPixel(grid.y + i * high), GRID, 1 / scale);
      [0, 1].forEach(function (end) {
        line(pixel(grid.x + end * grid.w), grid.y, pixel(grid.x + end * grid.w), grid.y + grid.h + 1, AXIS);
        line(grid.x, pixel(grid.y + end * grid.h), grid.x + grid.w + 1, pixel(grid.y + end * grid.h), AXIS);
      });
      line(pixel(middleX), grid.y, pixel(middleX), grid.y + grid.h, AXIS);
      if (inside(zeroY)) {
        line(grid.x, pixel(zeroY), grid.x + grid.w, pixel(zeroY), AXIS);
        for (i = 1; i < h.across * 5; i++) line(pixel(grid.x + i * division / 5), pixel(zeroY) - 3, pixel(grid.x + i * division / 5), pixel(zeroY) + 3, AXIS);
      }
      for (i = 1; i < h.down * 5; i++) line(pixel(middleX) - 3, pixel(grid.y + i * high / 5), pixel(middleX) + 3, pixel(grid.y + i * high / 5), AXIS);

      // The trigger level's discreet dashed line, under the trace - and its moment's, down the grid - as CRT's own.
      var triggerX = middleX - v.timeOffset / v.time * division;
      c.save();
      c.globalAlpha = LEVEL_LINE_SHARE;
      c.setLineDash([LEVEL_LINE_DASH / scale, LEVEL_LINE_DASH / scale]);
      if (v.level !== null && inside(yOf(v.level))) line(grid.x, onPixel(yOf(v.level)), grid.x + grid.w, onPixel(yOf(v.level)), TRIGGER, 1 / scale);
      if (triggerX >= grid.x && triggerX <= grid.x + grid.w) line(onPixel(triggerX), grid.y, onPixel(triggerX), grid.y + grid.h, TRIGGER, 1 / scale);
      c.restore();

      var band = this.band();
      if (band) {
        c.save();
        c.globalAlpha = SELECTION_SHARE;
        c.fillStyle = SELECTION;
        c.fillRect(band.left, grid.y, band.right - band.left, grid.h);
        c.restore();
      }

      this.drawTrace(c, scale, moment + v.timeOffset, yOf);

      // The values of every division there is room for.
      c.font = text + "px ui-sans-serif,system-ui,\"Segoe UI\",Roboto,Arial,sans-serif";
      c.fillStyle = AXIS_TEXT;
      var times = [], volts = [], u = unitOf(Math.abs(v.timeOffset) + Math.max(1, h.across / 2) * v.time), perVolt = v.volts >= 0.1 * HAIR ? [1, "V"] : v.volts >= 1e-4 * HAIR ? [1e-3, "mV"] : [1e-6, MICRO + "V"];
      for (i = 0; i <= h.across; i++) times.push(axisText(v.timeOffset + (i - h.across / 2) * v.time, v.time, u[0], u[1]));
      for (i = 0; i <= h.down; i++) volts.push(axisText((h.down / 2 - i) * v.volts - offset, v.volts, perVolt[0], perVolt[1]));
      var widest = Math.max.apply(null, times.map(function (t) { return c.measureText(t).width; })) + 10, every = Math.max(1, Math.ceil(widest / division));
      c.textAlign = "center";
      c.textBaseline = "top";
      for (i = 0; i <= h.across; i++) if ((i - Math.floor((h.across + 1) / 2)) % every === 0) c.fillText(times[i], grid.x + i * division, grid.y + grid.h + 8 * unit);
      // The volts where the 0 V flag does not stand: it says that one - and stands at the edge 0 V is past, off the screen.
      var flagY = Math.max(grid.y, Math.min(grid.y + grid.h, zeroY)), zeroOff = zeroY < grid.y - 0.5 ? 1 : zeroY > grid.y + grid.h + 0.5 ? -1 : 0;
      every = Math.max(1, Math.ceil(text * 1.2 / high));
      c.textAlign = "right";
      c.textBaseline = "middle";
      for (i = 0; i <= h.down; i++) {
        if ((i - Math.floor((h.down + 1) / 2)) % every === 0 && !(Math.abs(grid.y + i * high - flagY) < ZERO_FLAG_CLEAR * text)) c.fillText(volts[i], grid.x - 14 * unit, grid.y + i * high);
      }

      // 0 V's flag, its "0V" the volt labels' size - the trigger's level and its moment.
      zeroFlag(flagY, grid.x, text, zeroOff).forEach(function (shape) {
        c.fillStyle = TRACE;
        c.beginPath();
        c.moveTo(shape[0][0], shape[0][1]);
        for (var k = 1; k < shape.length; k++) c.lineTo(shape[k][0], shape[k][1]);
        c.closePath();
        c.fill();
      });
      c.font = "700 " + text + "px ui-sans-serif,system-ui,\"Segoe UI\",Roboto,Arial,sans-serif";
      c.fillStyle = BACKGROUND;
      c.textAlign = "center";
      c.fillText(ZERO_FLAG_TEXT, grid.x - (ZERO_FLAG_BACK + ZERO_FLAG_POINT) / 2 * text - 0.5, flagY);
      c.font = text + "px ui-sans-serif,system-ui,\"Segoe UI\",Roboto,Arial,sans-serif";
      var size = 8 * unit;
      function arrow(x, y, dx, dy, color) { c.fillStyle = color; c.beginPath(); c.moveTo(x, y); c.lineTo(x - dx * size - dy * size * 0.7, y - dy * size - dx * size * 0.7); c.lineTo(x - dx * size + dy * size * 0.7, y - dy * size + dx * size * 0.7); c.fill(); }
      if (v.level !== null) {
        var levelY = Math.max(grid.y, Math.min(grid.y + grid.h, yOf(v.level)));
        arrow(grid.x + grid.w + 1, levelY, -1, 0, TRIGGER);
        c.textAlign = "left";
        c.fillText(levelText(v.level), grid.x + grid.w + 13 * unit, levelY);
      }

      // Where the two markers are taken by the pointer: the level's arrow and its words, 0V's flag and a little round it.
      this.marks = {
        level: v.level !== null ? levelY : null, levelFrom: grid.x + grid.w - 4,
        zero: flagY, zeroFrom: grid.x - (ZERO_FLAG_BACK + 0.2) * text, zeroTo: grid.x + 4, zeroReach: (ZERO_FLAG_HALF + 0.3) * text,
        reach: Math.max(8, size)
      };
      // The trigger where it is - off the screen, a marker at the edge it is past pointing out to it (VirtualScopeGeometry.TriggerMoment).
      if (triggerX < grid.x) arrow(grid.x, grid.y - 8 * unit, -1, 0, TRIGGER);
      else if (triggerX > grid.x + grid.w) arrow(grid.x + grid.w, grid.y - 8 * unit, 1, 0, TRIGGER);
      else {
        arrow(triggerX, grid.y - 1, 0, 1, TRIGGER);
        this.drawEdge(c, triggerX + 12 * unit, grid.y - 16 * unit, unit);
      }
      if (this.selection) {
        // The time outside it darkened, over the trace - so it stands out however thick the trace is - and its ends in its color.
        c.save();
        c.globalAlpha = SELECTION_SHADE;
        c.fillStyle = BACKGROUND;
        if (!band) c.fillRect(grid.x, grid.y, grid.w, grid.h);
        else { c.fillRect(grid.x, grid.y, band.left - grid.x, grid.h); c.fillRect(band.right, grid.y, grid.x + grid.w - band.right, grid.h); }
        c.restore();
      }
      if (band) {
        if (band.starts) line(Math.floor(band.left * scale) / scale + 0.5 / scale, grid.y, Math.floor(band.left * scale) / scale + 0.5 / scale, grid.y + grid.h, SELECTION, 1 / scale);
        if (band.ends) line(Math.floor(band.right * scale) / scale + 0.5 / scale, grid.y, Math.floor(band.right * scale) / scale + 0.5 / scale, grid.y + grid.h, SELECTION, 1 / scale);

        // Its span, at the foot of its band - at its top, the crosshair's box stands.
        var said = momentText(this.selection.to - this.selection.from, v.time);
        c.font = "700 " + text + "px ui-sans-serif,system-ui,\"Segoe UI\",Roboto,Arial,sans-serif";
        c.textAlign = "center";
        c.textBaseline = "middle";
        var half = c.measureText(said).width / 2 + 5 * unit, tagX = grid.w > 2 * half ? Math.max(grid.x + half, Math.min(grid.x + grid.w - half, (band.left + band.right) / 2)) : grid.x + grid.w / 2;
        c.fillStyle = SELECTION;
        c.fillRect(tagX - half, grid.y + grid.h - 4 * unit - text * 1.5, 2 * half, text * 1.5);
        c.fillStyle = BACKGROUND;
        c.fillText(said, tagX, grid.y + grid.h - 4 * unit - text * 0.75);
        c.font = text + "px ui-sans-serif,system-ui,\"Segoe UI\",Roboto,Arial,sans-serif";
      }
      if (this.cursor) this.drawCursor(c, text, moment, offset, yOf);
      this.read(moment);
    },

    // Where the selection is drawn, cut to the grid, and whether its own ends are on it - null for none, or one off the screen.
    band: function () {
      if (!this.selection) return null;
      var grid = this.grid, v = this.view, middle = grid.x + grid.w / 2, perSecond = grid.division / v.time;
      var left = middle + (this.selection.from - v.timeOffset) * perSecond, right = middle + (this.selection.to - v.timeOffset) * perSecond;
      if (right < grid.x || left > grid.x + grid.w) return null;
      return { left: Math.max(grid.x, left), right: Math.min(grid.x + grid.w, right), starts: left >= grid.x, ends: right <= grid.x + grid.w };
    },

    // Its line over a soft halo of itself: the halo drawn some three times smaller, blurred there and drawn large - soft anyway, and a blur of
    // the whole screen 25 times a second is more than some browsers can.
    drawTrace: function (c, scale, middle, yOf) {
      var grid = this.grid, size = Math.max(0.3, Math.min(1.5, grid.w / 900)), cell = Math.max(1, Math.min(4, Math.round(3 * size * scale)));
      var small = this.halo, wide = Math.ceil(grid.w * scale / cell), tall = Math.ceil(grid.h * scale / cell), s = small.getContext("2d");
      if (wide < 2 || tall < 2) return;
      if (small.width !== wide || small.height !== tall) { small.width = wide; small.height = tall; }
      s.setTransform(1, 0, 0, 1, 0, 0);
      s.clearRect(0, 0, wide, tall);
      s.setTransform(scale / cell, 0, 0, scale / cell, -grid.x * scale / cell, -grid.y * scale / cell);
      s.shadowColor = TRACE;
      s.shadowBlur = 10 * size * scale / cell;
      this.drawLine(s, scale / cell, 2.4, middle, yOf);

      c.save();
      c.beginPath();
      c.rect(grid.x, grid.y, grid.w, grid.h);
      c.clip();
      c.globalAlpha = 0.5;
      c.imageSmoothingEnabled = true;
      c.drawImage(small, grid.x, grid.y, wide * cell / scale, tall * cell / scale);
      c.restore();
      this.drawLine(c, scale, Math.max(1, 2 * Math.min(1, size)), middle, yOf);
    },

    // Column by column of the screen's own pixels, from the least to the most of the points in it - or, zoomed in, the line between them.
    drawLine: function (c, scale, thick, middle, yOf) {
      var trace = this.trace, h = trace.h, v = this.view, grid = this.grid;
      var columns = Math.round(grid.w * scale), perColumn = v.time * h.across / columns, left = middle - v.time * h.across / 2;
      var from = (left - h.first) / h.step, pointsPerColumn = perColumn / h.step, bottom = grid.y + grid.h;

      c.save();
      c.beginPath();
      c.rect(grid.x, grid.y, grid.w, grid.h);
      c.clip();

      if (pointsPerColumn <= 0.5) {
        c.strokeStyle = TRACE;
        c.lineWidth = thick;
        c.lineJoin = "round";
        c.beginPath();
        var begun = false;
        for (var p = Math.max(0, Math.floor(from)); p <= Math.min(trace.codes.length - 1, Math.ceil(from + columns * pointsPerColumn)); p++) {
          var x = grid.x + (p - from) / pointsPerColumn / scale, y = yOf(trace.volts(trace.codes[p]));
          if (begun) c.lineTo(x, y); else { c.moveTo(x, y); begun = true; }
        }
        c.stroke();
      } else {
        c.fillStyle = TRACE;
        c.beginPath();
        for (var column = 0; column < columns; column++) {
          var a = from + column * pointsPerColumn, b = a + pointsPerColumn, inIt = trace.minMax(Math.ceil(a), Math.ceil(b)), least = inIt ? inIt[0] : Infinity, most = inIt ? inIt[1] : -Infinity;
          var atA = trace.codeAt(a), atB = trace.codeAt(b);
          if (atA !== null) { least = Math.min(least, atA); most = Math.max(most, atA); }
          if (atB !== null) { least = Math.min(least, atB); most = Math.max(most, atB); }
          if (least > most) continue;
          var high = Math.max(grid.y, Math.min(bottom - 1, yOf(trace.volts(most)))), low = Math.max(grid.y, Math.min(bottom - 1, yOf(trace.volts(least))));
          c.rect(grid.x + column / scale - (thick - 1 / scale) / 2, high - thick / 2, thick, low - high + thick);
        }
        c.fill();
      }
      c.restore();
    },

    // Which way it triggers, as an oscilloscope draws it.
    drawEdge: function (c, x, y, unit) {
      var v = this.view;
      var points = v.pulse ? (v.pulse.high ? [[0, 10], [4, 10], [4, 0], [10, 0], [10, 10], [14, 10]] : [[0, 0], [4, 0], [4, 10], [10, 10], [10, 0], [14, 0]])
        : v.edge === "NEG" ? [[0, 0], [7, 0], [7, 10], [14, 10]] : v.edge === "RFAL" ? [[0, 10], [4, 10], [4, 0], [10, 0], [10, 10], [14, 10]] : [[0, 10], [7, 10], [7, 0], [14, 0]];
      c.strokeStyle = TRIGGER;
      c.lineWidth = 1.8 * unit;
      c.beginPath();
      points.forEach(function (p, i) { if (i === 0) c.moveTo(x + p[0] * unit, y + p[1] * unit); else c.lineTo(x + p[0] * unit, y + p[1] * unit); });
      c.stroke();
    },

    // The lines at the pointer, a fiftieth of a division or so at a time (ScopeSnap), and what is measured there.
    drawCursor: function (c, text, moment, offset, yOf) {
      var trace = this.trace, h = trace.h, v = this.view, grid = this.grid, at = this.cursor;
      if (at.x < grid.x || at.x > grid.x + grid.w || at.y < grid.y || at.y > grid.y + grid.h) return;

      var step = fine(v.time), from = Math.round(((at.x - grid.x) / grid.division - h.across / 2) * v.time / step) * step, x = grid.x + grid.w / 2 + from / v.time * grid.division;
      var voltsStep = fine(v.volts);
      var volts = Math.round(((grid.y + grid.h / 2 - at.y) / grid.high * v.volts - offset) / voltsStep) * voltsStep, y = yOf(volts);

      [[BACKGROUND, 3], [CURSOR, 1]].forEach(function (pen) {
        c.strokeStyle = pen[0];
        c.lineWidth = pen[1];
        c.globalAlpha = pen[1] === 3 ? 0.7 : 1;
        c.beginPath();
        c.moveTo(Math.floor(x) + 0.5, grid.y);
        c.lineTo(Math.floor(x) + 0.5, grid.y + grid.h);
        c.moveTo(grid.x, Math.floor(y) + 0.5);
        c.lineTo(grid.x + grid.w, Math.floor(y) + 0.5);
        c.stroke();
      });
      c.globalAlpha = 1;

      // Its volts on the axis.
      var said = cursorVoltsText(volts, v.volts);
      c.textBaseline = "middle";
      c.textAlign = "right";
      var wide = c.measureText(said).width;
      c.fillStyle = CURSOR;
      c.fillRect(grid.x - 12 - wide, y - text * 0.75, wide + 10, text * 1.5);
      c.fillStyle = BACKGROUND;
      c.fillText(said, grid.x - 7, y);

      var since = v.timeOffset + from, round = this.around(moment + since, step), moments = momentText(since, v.time);

      // Its moment under the axis, and a ring at the least and the most of the trace there.
      c.textAlign = "center";
      var across = c.measureText(moments).width + 10, tagY = grid.y + grid.h + 8 * Math.max(0.6, Math.min(1.5, this.canvas.getBoundingClientRect().width / 900)) + text * 0.5;
      c.fillStyle = CURSOR;
      c.fillRect(x - across / 2, tagY - text * 0.75, across, text * 1.5);
      c.fillStyle = BACKGROUND;
      c.fillText(moments, x, tagY);
      (round ? [round.least, round.most] : []).forEach(function (there) {
        c.beginPath();
        c.arc(x, Math.max(grid.y, Math.min(grid.y + grid.h, yOf(there))), 4, 0, 7);
        c.fillStyle = BACKGROUND;
        c.fill();
        c.strokeStyle = CURSOR;
        c.lineWidth = 1.6;
        c.stroke();
      });

      var font = c.font, value = function (n) { return round ? voltsText(n) : "-"; };
      var rows = [["Time", moments], ["Vpp", value(round && round.most - round.least)], ["Vmax", value(round && round.most)], ["Vavg", value(round && round.average)], ["Vmin", value(round && round.least)]];
      // As wide whatever it says - of what it could say at these settings, as CRT's (VirtualScopeWording.WidestCursorValues).
      c.font = "700 " + font;
      var widest = Math.max(c.measureText(momentText(-(Math.abs(v.timeOffset) + v.time * h.across / 2), v.time).replace(/[0-9]/g, "8")).width, c.measureText("-88.8mV").width);
      c.font = font;
      var lineHeight = text * 1.45, boxWidth = Math.max(text * 8.6, c.measureText("Vmax").width + widest + 28), boxHeight = rows.length * lineHeight + 10, boxX = x + 8 + boxWidth <= grid.x + grid.w ? x + 8 : x - 8 - boxWidth, boxY = grid.y + 6;
      c.fillStyle = CURSOR_BOX;
      c.strokeStyle = CURSOR_BOX_EDGE;
      c.lineWidth = 1;
      c.beginPath();
      if (c.roundRect) c.roundRect(boxX, boxY, boxWidth, boxHeight, 5); else c.rect(boxX, boxY, boxWidth, boxHeight);
      c.fill();
      c.stroke();
      rows.forEach(function (row, i) {
        var rowY = boxY + 5 + (i + 0.5) * lineHeight;
        c.font = font;
        c.textAlign = "left";
        c.fillStyle = AXIS_TEXT;
        c.fillText(row[0], boxX + 8, rowY);
        c.font = "700 " + font;
        c.textAlign = "right";
        c.fillStyle = CURSOR;
        c.fillText(row[1], boxX + boxWidth - 8, rowY);
      });
    },

    // The most, average and least within `wide` seconds round `seconds`.
    around: function (seconds, wide) {
      var trace = this.trace, h = trace.h;
      if (wide / h.step < 2) {
        var code = trace.codeAt((seconds - h.first) / h.step);
        return code === null ? null : { most: trace.volts(code), average: trace.volts(code), least: trace.volts(code) };
      }
      var from = Math.max(0, trace.index(seconds - wide / 2)), to = Math.min(trace.codes.length, trace.index(seconds + wide / 2) + 1), extremes = to > from ? trace.minMax(from, to) : null;
      if (!extremes) return null;
      var every = Math.max(1, Math.floor((to - from) / 20000)), sum = 0, count = 0;
      for (var i = from; i < to; i += every) { sum += trace.codes[i]; count++; }
      return { most: trace.volts(extremes[1]), average: trace.volts(sum / count), least: trace.volts(extremes[0]) };
    },

    // What the trace on screen measures, a few times a second.
    read: function (moment) {
      var now = Date.now();
      if (now - this.readAt < 250) return;
      this.readAt = now;
      var half = this.view.time * this.trace.h.across / 2, middle = moment + this.view.timeOffset, values = this.values, m, duty;
      if (this.selection) {
        // A part selected: of it alone, its own frequency and duty cycle.
        var from = Math.max(0, this.trace.index(moment + this.selection.from)), to = Math.min(this.trace.codes.length, this.trace.index(moment + this.selection.to) + 1);
        m = to - from >= 2 ? this.trace.measure(from, to, true) : null;
        duty = m && !m.isSteady ? this.trace.dutyBetween(from, to) : null;
      } else {
        m = this.trace.measure(this.trace.index(middle - half), this.trace.index(middle + half) + 1);
        duty = m && !m.isSteady ? this.trace.duty() : null;
      }
      this.readings.classList.toggle("selected", !!this.selection);
      values.Frequency.textContent = m && m.frequency !== null && !m.isSteady ? frequencyText(m.frequency) : "-";
      values.Vpp.textContent = m ? voltsText(m.most - m.least) : "-";
      values.Vmax.textContent = m ? voltsText(m.most) : "-";
      values.Vavg.textContent = m ? voltsText(m.average) : "-";
      values.Vmin.textContent = m ? voltsText(m.least) : "-";
      values.Duty.textContent = duty === null ? "-" : (duty * 100).toFixed(1) + "%";
    }
  };

  // ---- the page -----------------------------------------------------------------------------------

  // ###########################################################################################
  // A DEEP CAPTURE OPENED LARGE IS REPLAYED AT ONCE (owner request, 2026-12-06: "the web should not only be a static image showing a
  // one-frame snapshot - it should show the same interactive virtual oscilloscope"; asked, "Yes, straight away" - a "Replay" button over
  // its picture until then): opened from its thumbnail, by the keys, the wheel or a link to it, the page opened on it too. Its picture is
  // what is seen while the recording is read, and in its place where it cannot be - or with no script.
  // ###########################################################################################

  // The last few recordings decoded, so that going back to one is at once.
  var kept = new Map(), asked = 0, now = null;

  async function traceAt(url) {
    if (kept.has(url)) return kept.get(url);
    var answer = await fetch(url, { credentials: "same-origin" });
    if (!answer.ok) return null;
    var trace = await decode(new Uint8Array(await answer.arrayBuffer()));
    if (!trace) return null;
    if (kept.size >= 3) kept.delete(kept.keys().next().value);
    kept.set(url, trace);
    return trace;
  }

  function stop() {
    asked++;
    if (now) { now.end(); now = null; }
  }

  // `status` is the line over the picture that says the recording is being read - or that it could not be. A link to a view of it
  // followed, the replay starts with that view.
  async function replay(status) {
    stop();
    var ask = asked, words = status.querySelector("span"), was = status.getAttribute("data-words") || words.textContent, trace = null, view = null;
    var recording = status.getAttribute("data-recording"), viewAsked = linkedView(recording);
    status.setAttribute("data-words", was);
    words.textContent = was;
    try { trace = await traceAt(recording); } catch (x) { trace = null; }
    try { view = await viewAsked; } catch (x) { view = null; }
    if (ask !== asked) return;
    if (!trace) { words.textContent = "The recording could not be read - its picture is shown"; return; }
    if (view) linkUsed = true;
    now = new Player(status.parentElement, trace, view || status.getAttribute("data-view"));
    now.recording = recording;
    now.canvas.focus({ preventScroll: true });
  }

  // ###########################################################################################
  // "COPY LINK" UNDER A DEEP CAPTURE BEING REPLAYED COPIES A SHORT LINK TO ITS VIEW (owner request, 2026-12-08: ""Copy link" on an
  // opened deep scan should link directly to the view (zoom level, time, selection etc.) ... save that as a short-link for the
  // collection, so the URL does not get cramped"; asked, "Short link on server"; CollectionViewLinks): the view sent to the collection's
  // "views", the link it answers copied - the capture's own where none could be made, and said so. That link followed opens the page on
  // "?v=<code>#view.<anchor>", and the replay starts with the view the code names, once.
  // ###########################################################################################

  // A recording's checksum, and its collection's page, by the address it is read from: "<page>/<sha256>.crtrec".
  function sha256Of(recording) { var match = /([0-9a-f]{64})\.[a-z]+$/i.exec(recording || ""); return match ? match[1].toLowerCase() : null; }
  function pageOf(recording) { return String(recording || "").replace(/\/[^\/]*$/, ""); }

  var linkCode = new URLSearchParams(location.search).get("v"), linked = null, linkUsed = false;

  // The view the link followed names for this recording - null for none, or for another capture's.
  function linkedView(recording) {
    if (linkUsed || !/^[a-z2-9]{8}$/.test(linkCode || "") || !sha256Of(recording)) return Promise.resolve(null);
    if (!linked) {
      linked = fetch(pageOf(recording) + "/views/" + linkCode, { credentials: "same-origin" })
        .then(function (answer) { return answer.ok ? answer.json() : null; })
        .catch(function () { return null; });
    }
    return linked.then(function (link) { return link && link.recording === sha256Of(recording) && typeof link.view === "string" ? link.view : null; });
  }

  // The link let go of as another capture is opened, or none: it was of the one it opened.
  function dropLink() {
    if (linkCode === null) return;
    linkCode = null;
    linkUsed = true;
    var rest = new URLSearchParams(location.search);
    rest.delete("v");
    var query = rest.toString();
    history.replaceState(history.state, "", location.pathname + (query ? "?" + query : "") + location.hash);
  }

  // `text` - a promise of it - on the clipboard: while the click still counts as one where a browser takes a promise (ClipboardItem),
  // else once it is there.
  function copy(text) {
    if (window.ClipboardItem && navigator.clipboard.write) {
      try {
        return navigator.clipboard.write([new ClipboardItem({ "text/plain": text.then(function (t) { return new Blob([t], { type: "text/plain" }); }) })])
          .catch(function () { return text.then(function (t) { return navigator.clipboard.writeText(t); }); });
      } catch (x) { /* a browser taking no promise in it */ }
    }
    return text.then(function (t) { return navigator.clipboard.writeText(t); });
  }

  // Before the page's own "Copy link", which copies the capture's address.
  document.addEventListener("click", function (e) {
    var b = e.target.closest && e.target.closest("[data-copy]");
    if (!b || !now || !now.recording || !navigator.clipboard || b.closest(".modal") !== now.root.closest(".modal")) return;
    e.preventDefault();
    e.stopPropagation();

    // The button's own words kept once - a second click while it said "Copied" kept that, and it said so for good.
    if (!b.hasAttribute("data-label")) b.setAttribute("data-label", b.textContent);
    var player = now, words = b.getAttribute("data-label"), fallback = b.getAttribute("data-copy"), why = null;
    var link = fetch(pageOf(player.recording) + "/views", {
      method: "POST", credentials: "same-origin", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ recording: sha256Of(player.recording), view: player.viewText() })
    })
      .then(function (answer) { return answer.json().catch(function () { return null; }).then(function (body) { return answer.ok ? body : { message: body && body.message }; }); })
      .catch(function () { return null; })
      .then(function (answer) {
        if (answer && typeof answer.link === "string") return answer.link;
        why = answer && typeof answer.message === "string" ? answer.message : "No link to this view could be made - the link to the capture was copied instead.";
        return fallback;
      });
    copy(link).then(function () {
      b.textContent = "Copied";
      setTimeout(function () { b.textContent = words; }, 1500);
      if (why && now === player) player.note(why);
    }, function () {
      // Nothing copied - the page's own copy was held back above, so it is said here.
      if (now === player) player.note("The link could not be copied - select the address in the browser's address bar and copy it from there.");
    });
  }, true);

  // The capture the address opens - by its id, as ":target" is not yet set while the page is still being read.
  function viewer() {
    var modal = location.hash.length > 1 ? document.getElementById(location.hash.slice(1)) : null;
    return modal && modal.classList.contains("modal") ? modal : null;
  }

  // The capture seen large replayed, if it is a deep capture - nothing replayed with none open.
  function replayShown() {
    stop();
    var modal = viewer(), status = modal && modal.querySelector(".replay");
    if (status) replay(status);
  }

  // The replay's keys before the viewer's own - Up and Down its trigger level, + and - its time, Space a pause; Esc, Left and Right are the
  // viewer's, closing the capture or going to another.
  document.addEventListener("keydown", function (e) {
    if (!now || e.altKey || e.ctrlKey || e.metaKey || e.key === "Escape" || document.querySelector(".info:popover-open")) return;
    if (e.target.closest && e.target.closest("select")) { e.stopPropagation(); return; }
    if (!now.key(e)) return;
    e.preventDefault();
    e.stopPropagation();
  }, true);

  // Another capture opened - or none - and the page opened on one.
  window.addEventListener("hashchange", function () { dropLink(); replayShown(); });

  document.documentElement.classList.add("replays");
  replayShown();
})();
