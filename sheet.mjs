// make.fun's tiny spreadsheet evaluator: the formula subset SPEC.md states, evaluated exactly as it says. The generator
// evaluates every drawn workbook with it to know each formula cell's value (the instance's key), and reference/ holds the
// same file byte for byte. Its semantics follow formulajs 1.0.8 (MIT, Copyright (c) 2014 Sutoiku, Inc.) for the
// functions and fast-formula-parser 1.0.19 (MIT, Copyright (c) 2019 Dishu(Lester) Lyu) for the grammar, the coercions
// and the errors, cut to the subset; no code of either is copied.
//
// Pure: no clock, no file, no import. `edges` counts the evaluation's edge events (a coercion off the plain path, a
// cross-type or case-folded comparison, an error made): the generator keeps its plain workbooks free of them.

export const ERROR_CODES = Object.freeze(['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#CIRC!']);
const E = Object.freeze(Object.fromEntries(ERROR_CODES.map((c) => [c, Object.freeze({ e: c })])));
export const errorOf = (code) => E[code];
export const isError = (v) => v !== null && typeof v === 'object' && typeof v.e === 'string';

/** The serial of the earliest date DATE answers (Excel's serial for the first of March 1900) and the latest. */
export const SERIAL_MIN = 61;
export const SERIAL_MAX = 2958465;

// ---------------------------------------------------------------- cells

const COLS = 26;
const ROWS = 999;
const keyOf = (c, r) => r * 32 + c;
export const refName = (c, r) => String.fromCharCode(64 + c) + r;

/** A cell's content as typed: a formula (=...), text ('... or anything else), a boolean or a number. */
export function constantOf(content) {
  if (content.startsWith("'")) return content.slice(1);
  if (content === 'TRUE') return true;
  if (content === 'FALSE') return false;
  if (/^-?\d+(\.\d+)?$/.test(content)) return Number(content);
  return content;
}

/** workbook.txt's lines: [{ref, c, r, content}] in file order. */
export function parseWorkbook(text) {
  const cells = [];
  for (const line of text.split('\n')) {
    if (line === '') continue;
    const tab = line.indexOf('\t');
    const m = /^([A-Z])([1-9]\d{0,2})$/.exec(line.slice(0, tab));
    if (tab < 0 || m === null) throw new Error('workbook.txt: a line that is no <ref>\\t<content>: ' + JSON.stringify(line.slice(0, 40)));
    cells.push({ ref: m[0], c: m[1].charCodeAt(0) - 64, r: Number(m[2]), content: line.slice(tab + 1) });
  }
  return cells;
}

// ---------------------------------------------------------------- the grammar

const TOKEN_RE = /\s*(?:(\d+(?:\.\d+)?)|("(?:[^"]|"")*")|(\$?[A-Z]\$?[1-9]\d{0,2}(?::\$?[A-Z]\$?[1-9]\d{0,2})?)(?![A-Za-z0-9_.(])|([A-Za-z_][A-Za-z0-9_.]*)|(<>|<=|>=|[-+*/^&=<>%(),]))/y;

function tokens(src) {
  const out = [];
  TOKEN_RE.lastIndex = 0;
  let at = 0;
  while (at < src.length) {
    if (/^\s*$/.test(src.slice(at))) break;
    TOKEN_RE.lastIndex = at;
    const m = TOKEN_RE.exec(src);
    if (m === null) throw new SyntaxError('no token at ' + at + ' of ' + JSON.stringify(src));
    at = TOKEN_RE.lastIndex;
    if (m[1] !== undefined) out.push({ t: 'num', v: Number(m[1]) });
    else if (m[2] !== undefined) out.push({ t: 'str', v: m[2].slice(1, -1).replaceAll('""', '"') });
    else if (m[3] !== undefined) out.push({ t: 'ref', v: m[3].replaceAll('$', '') });
    else if (m[4] !== undefined) out.push({ t: 'word', v: m[4].toUpperCase() });
    else out.push({ t: 'op', v: m[5] });
  }
  return out;
}

const cellOf = (s) => ({ c: s.charCodeAt(0) - 64, r: Number(s.slice(1)) });

/** A formula's syntax tree (the text after its =). */
export function parseFormula(src) {
  const ts = tokens(src);
  let i = 0;
  const peek = () => ts[i];
  const isOp = (v) => ts[i] !== undefined && ts[i].t === 'op' && ts[i].v === v;
  const expect = (v) => {
    if (!isOp(v)) throw new SyntaxError('expected ' + v + ' in ' + JSON.stringify(src));
    i++;
  };
  const binary = (next, ops) => () => {
    let a = next();
    while (ts[i] !== undefined && ts[i].t === 'op' && ops.includes(ts[i].v)) {
      const op = ts[i++].v;
      a = { k: 'bin', op, a, b: next() };
    }
    return a;
  };
  const primary = () => {
    const t = ts[i++];
    if (t === undefined) throw new SyntaxError('unexpected end of ' + JSON.stringify(src));
    if (t.t === 'num') return { k: 'lit', v: t.v };
    if (t.t === 'str') return { k: 'lit', v: t.v };
    if (t.t === 'ref') {
      const [p, q] = t.v.split(':');
      if (q === undefined) return { k: 'ref', ...cellOf(p) };
      const a = cellOf(p);
      const b = cellOf(q);
      return { k: 'range', c1: Math.min(a.c, b.c), r1: Math.min(a.r, b.r), c2: Math.max(a.c, b.c), r2: Math.max(a.r, b.r) };
    }
    if (t.t === 'word') {
      if (isOp('(')) {
        i++;
        const args = [];
        if (!isOp(')')) {
          args.push(comparison());
          while (isOp(',')) {
            i++;
            args.push(comparison());
          }
        }
        expect(')');
        return { k: 'fn', name: t.v, args };
      }
      if (t.v === 'TRUE' || t.v === 'FALSE') return { k: 'lit', v: t.v === 'TRUE' };
      return { k: 'name', v: t.v };
    }
    if (t.v === '(') {
      const e = comparison();
      expect(')');
      return e;
    }
    throw new SyntaxError('unexpected ' + t.v + ' in ' + JSON.stringify(src));
  };
  const unary = () => {
    if (isOp('-') || isOp('+')) {
      const op = ts[i++].v;
      return { k: 'neg', op, a: unary() };
    }
    return primary();
  };
  const percent = () => {
    let a = unary();
    while (isOp('%')) {
      i++;
      a = { k: 'pct', a };
    }
    return a;
  };
  const power = binary(percent, ['^']);
  const product = binary(power, ['*', '/']);
  const sum = binary(product, ['+', '-']);
  const concat = binary(sum, ['&']);
  const comparison = binary(concat, ['=', '<>', '<', '>', '<=', '>=']);
  const tree = comparison();
  if (peek() !== undefined) throw new SyntaxError('trailing ' + peek().v + ' in ' + JSON.stringify(src));
  return tree;
}

/** Every cell a tree names (single references and every cell of every range), each {c, r}; ranges as rectangles. */
function namesOf(tree, singles, rects) {
  if (tree.k === 'ref') singles.push(tree);
  else if (tree.k === 'range') rects.push(tree);
  else if (tree.k === 'bin') {
    namesOf(tree.a, singles, rects);
    namesOf(tree.b, singles, rects);
  } else if (tree.k === 'neg' || tree.k === 'pct') namesOf(tree.a, singles, rects);
  else if (tree.k === 'fn') for (const a of tree.args) namesOf(a, singles, rects);
}

// ---------------------------------------------------------------- the sheet

/**
 * A sheet over parseWorkbook's cells. valueOf(ref) is a cell's value: a number, a string, a boolean, an error ({e}) or
 * null (blank). `asts` (optional) caches parsed formulas by their text across sheets.
 */
export function makeSheet(cells, asts = new Map()) {
  const at = new Map();
  for (const cell of cells) {
    if (cell.c < 1 || cell.c > COLS || cell.r < 1 || cell.r > ROWS) throw new Error('a cell off the grid: ' + cell.ref);
    const formula = cell.content.startsWith('=');
    let ast = null;
    if (formula) {
      const src = cell.content.slice(1);
      ast = asts.get(src);
      if (ast === undefined) {
        ast = parseFormula(src);
        asts.set(src, ast);
      }
    }
    at.set(keyOf(cell.c, cell.r), { ...cell, formula, ast, value: formula ? undefined : constantOf(cell.content) });
  }
  const sheet = { edges: 0 };

  // The static reference graph and its cycles (Tarjan): a formula cell on a cycle is #CIRC!.
  const formulas = [...at.values()].filter((x) => x.formula);
  const deps = new Map();
  for (const f of formulas) {
    const singles = [];
    const rects = [];
    namesOf(f.ast, singles, rects);
    const out = new Set();
    for (const s of singles) {
      const g = at.get(keyOf(s.c, s.r));
      if (g !== undefined && g.formula) out.add(g);
    }
    for (const q of rects) for (const g of formulas) if (g.c >= q.c1 && g.c <= q.c2 && g.r >= q.r1 && g.r <= q.r2) out.add(g);
    deps.set(f, [...out]);
  }
  const circular = new Set();
  {
    let n = 0;
    const index = new Map();
    const low = new Map();
    const stack = [];
    const on = new Set();
    const visit = (v) => {
      index.set(v, n);
      low.set(v, n);
      n++;
      stack.push(v);
      on.add(v);
      for (const w of deps.get(v)) {
        if (!index.has(w)) {
          visit(w);
          low.set(v, Math.min(low.get(v), low.get(w)));
        } else if (on.has(w)) low.set(v, Math.min(low.get(v), index.get(w)));
      }
      if (low.get(v) === index.get(v)) {
        const comp = [];
        let w;
        do {
          w = stack.pop();
          on.delete(w);
          comp.push(w);
        } while (w !== v);
        if (comp.length > 1 || deps.get(v).includes(v)) for (const x of comp) circular.add(x);
      }
    };
    for (const f of formulas) if (!index.has(f)) visit(f);
  }

  const edge = () => {
    sheet.edges++;
  };
  const fail = (code) => {
    edge();
    return E[code];
  };
  const fin = (x) => (Number.isFinite(x) ? x : fail('#NUM!'));

  const cellValue = (c, r) => {
    const x = at.get(keyOf(c, r));
    if (x === undefined) return null;
    if (!x.formula) return x.value;
    if (circular.has(x)) return fail('#CIRC!');
    if (x.value === undefined) x.value = result(ev(x.ast));
    return x.value;
  };
  const result = (v) => (v === null ? 0 : v === undefined ? fail('#VALUE!') : v);

  const NUM_TEXT_RE = /^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/;
  const toNum = (v) => {
    if (typeof v === 'number') return v;
    if (v === null) return 0;
    if (isError(v)) return v;
    edge();
    if (typeof v === 'boolean') return v ? 1 : 0;
    const m = NUM_TEXT_RE.exec(v);
    if (m === null) return fail('#VALUE!');
    return m[2] === '%' ? Number(m[1]) / 100 : Number(m[1]);
  };
  const numText = (n) => {
    if (n === 0) return '0';
    const s = String(Number(n.toPrecision(15)));
    if (s !== String(n)) edge();
    return s;
  };
  const toText = (v) => {
    if (typeof v === 'string') return v;
    if (v === null) return '';
    if (isError(v)) return v;
    if (typeof v === 'boolean') {
      edge();
      return v ? 'TRUE' : 'FALSE';
    }
    return numText(v);
  };
  const toBool = (v) => {
    if (typeof v === 'boolean') return v;
    if (isError(v)) return v;
    edge();
    if (v === null) return false;
    if (typeof v === 'number') return v !== 0;
    const u = v.toUpperCase();
    if (u === 'TRUE') return true;
    if (u === 'FALSE') return false;
    return fail('#VALUE!');
  };
  const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
  /** -1, 0 or 1: a before b in the comparison order (numbers, then text case-folded, then FALSE and TRUE). */
  const order = (a, b) => {
    if (a === null || b === null) {
      edge();
      if (a === null && b === null) return 0;
      if (a === null) a = typeof b === 'number' ? 0 : typeof b === 'string' ? '' : false;
      else b = typeof a === 'number' ? 0 : typeof a === 'string' ? '' : false;
    }
    const ra = rank(a);
    const rb = rank(b);
    if (ra !== rb) {
      edge();
      return ra < rb ? -1 : 1;
    }
    if (ra === 1) {
      const la = a.toLowerCase();
      const lb = b.toLowerCase();
      if (la !== a || lb !== b) edge();
      return la < lb ? -1 : la > lb ? 1 : 0;
    }
    const x = Number(a);
    const y = Number(b);
    return x < y ? -1 : x > y ? 1 : 0;
  };
  const sameType = (a, b) => a !== null && b !== null && !isError(a) && !isError(b) && rank(a) === rank(b);

  const rectOf = (node) => (node.k === 'range' ? node : node.k === 'ref' ? { c1: node.c, r1: node.r, c2: node.c, r2: node.r } : null);
  const cellsOf = (q) => {
    const out = [];
    for (let r = q.r1; r <= q.r2; r++) for (let c = q.c1; c <= q.c2; c++) out.push(cellValue(c, r));
    return out;
  };
  /** The numbers SUM, AVERAGE, MIN and MAX read: a reference's numbers (its first error stops them), a value coerced. */
  const numbers = (args) => {
    const out = [];
    for (const a of args) {
      const q = rectOf(a);
      if (q !== null) {
        for (const v of cellsOf(q)) {
          if (isError(v)) return v;
          if (typeof v === 'number') out.push(v);
        }
      } else {
        const v = toNum(ev(a));
        if (isError(v)) return v;
        out.push(v);
      }
    }
    return out;
  };
  /** The position (0-based) MATCH and VLOOKUP find for v in list by match type t (0, 1 or -1), -1 when none. */
  const lookup = (v, list, t) => {
    let found = -1;
    for (let k = 0; k < list.length; k++) {
      const x = list[k];
      if (!sameType(x, v)) continue;
      const o = order(x, v);
      if (t === 0) {
        if (o === 0) return k;
      } else if (t === 1 ? o <= 0 : o >= 0) found = k;
      else break;
    }
    return found;
  };
  const whole = (v) => (isError(v) ? v : Math.trunc(v));
  const count = (args, lo, hi) => args.length >= lo && args.length <= hi;

  const FUNCTIONS = {
    SUM: (args) => {
      const xs = numbers(args);
      if (isError(xs)) return xs;
      let s = 0;
      for (const x of xs) s += x;
      return fin(s);
    },
    AVERAGE: (args) => {
      const xs = numbers(args);
      if (isError(xs)) return xs;
      if (xs.length === 0) return fail('#DIV/0!');
      let s = 0;
      for (const x of xs) s += x;
      return fin(s / xs.length);
    },
    MIN: (args) => {
      const xs = numbers(args);
      if (isError(xs)) return xs;
      let m = xs.length === 0 ? 0 : xs[0];
      for (const x of xs) if (x < m) m = x;
      return m;
    },
    MAX: (args) => {
      const xs = numbers(args);
      if (isError(xs)) return xs;
      let m = xs.length === 0 ? 0 : xs[0];
      for (const x of xs) if (x > m) m = x;
      return m;
    },
    COUNT: (args) => {
      let n = 0;
      for (const a of args) {
        const q = rectOf(a);
        if (q !== null) {
          for (const v of cellsOf(q)) if (typeof v === 'number') n++;
          continue;
        }
        const v = ev(a);
        if (typeof v === 'number') n++;
        else {
          edge();
          if (typeof v === 'boolean' || (typeof v === 'string' && !isError(toNum(v)))) n++;
        }
      }
      return n;
    },
    IF: (args) => {
      if (!count(args, 2, 3)) return fail('#VALUE!');
      const c = toBool(ev(args[0]));
      if (isError(c)) return c;
      if (c) return ev(args[1]);
      return args.length === 3 ? ev(args[2]) : false;
    },
    VLOOKUP: (args) => {
      if (!count(args, 3, 4)) return fail('#VALUE!');
      const v = ev(args[0]);
      if (isError(v)) return v;
      if (v === null) return fail('#N/A');
      const q = rectOf(args[1]);
      if (q === null) return fail('#VALUE!');
      const col = whole(toNum(ev(args[2])));
      if (isError(col)) return col;
      const approx = args.length === 4 ? toBool(ev(args[3])) : true;
      if (isError(approx)) return approx;
      if (col < 1) return fail('#VALUE!');
      if (col > q.c2 - q.c1 + 1) return fail('#REF!');
      const keys = cellsOf({ c1: q.c1, r1: q.r1, c2: q.c1, r2: q.r2 });
      const k = lookup(v, keys, approx ? 1 : 0);
      if (k < 0) return fail('#N/A');
      return cellValue(q.c1 + col - 1, q.r1 + k);
    },
    INDEX: (args) => {
      if (!count(args, 2, 3)) return fail('#VALUE!');
      const q = rectOf(args[0]);
      if (q === null) return fail('#VALUE!');
      let row = whole(toNum(ev(args[1])));
      if (isError(row)) return row;
      let col = 1;
      if (args.length === 3) {
        col = whole(toNum(ev(args[2])));
        if (isError(col)) return col;
      } else if (q.r1 === q.r2 && q.c2 > q.c1) {
        col = row;
        row = 1;
      }
      if (row < 1 || col < 1) return fail('#VALUE!');
      if (row > q.r2 - q.r1 + 1 || col > q.c2 - q.c1 + 1) return fail('#REF!');
      return cellValue(q.c1 + col - 1, q.r1 + row - 1);
    },
    MATCH: (args) => {
      if (!count(args, 2, 3)) return fail('#VALUE!');
      const v = ev(args[0]);
      if (isError(v)) return v;
      if (v === null) return fail('#N/A');
      const q = rectOf(args[1]);
      if (q === null) return fail('#VALUE!');
      let t = 1;
      if (args.length === 3) {
        t = whole(toNum(ev(args[2])));
        if (isError(t)) return t;
        t = Math.sign(t);
      }
      if (q.r1 !== q.r2 && q.c1 !== q.c2) return fail('#N/A');
      const k = lookup(v, cellsOf(q), t);
      return k < 0 ? fail('#N/A') : k + 1;
    },
    CONCAT: (args) => {
      let s = '';
      for (const a of args) {
        const q = rectOf(a);
        for (const v of q !== null ? cellsOf(q) : [ev(a)]) {
          const t = toText(v);
          if (isError(t)) return t;
          s += t;
        }
      }
      return s;
    },
    LEFT: (args) => side(args, true),
    RIGHT: (args) => side(args, false),
    LEN: (args) => {
      if (!count(args, 1, 1)) return fail('#VALUE!');
      const t = toText(ev(args[0]));
      return isError(t) ? t : t.length;
    },
    DATE: (args) => {
      if (!count(args, 3, 3)) return fail('#VALUE!');
      const p = [];
      for (const a of args) {
        const x = whole(toNum(ev(a)));
        if (isError(x)) return x;
        p.push(x);
      }
      const [y, m, d] = p;
      if (y < 1900 || y > 9999) return fail('#NUM!');
      const months = y * 12 + (m - 1);
      const yy = Math.floor(months / 12);
      const serial = daysFromCivil(yy, months - yy * 12 + 1, 1) + (d - 1) - EPOCH;
      if (serial < SERIAL_MIN || serial > SERIAL_MAX) return fail('#NUM!');
      return serial;
    },
    YEAR: (args) => part(args, 0),
    MONTH: (args) => part(args, 1),
    DAY: (args) => part(args, 2),
  };
  function side(args, left) {
    if (!count(args, 1, 2)) return fail('#VALUE!');
    const t = toText(ev(args[0]));
    if (isError(t)) return t;
    const n = args.length === 2 ? whole(toNum(ev(args[1]))) : 1;
    if (isError(n)) return n;
    if (n < 0) return fail('#VALUE!');
    return left ? t.slice(0, n) : n === 0 ? '' : t.slice(-n);
  }
  function part(args, k) {
    if (!count(args, 1, 1)) return fail('#VALUE!');
    let n = toNum(ev(args[0]));
    if (isError(n)) return n;
    n = Math.floor(n);
    if (n < SERIAL_MIN || n > SERIAL_MAX) return fail('#NUM!');
    return civilFromDays(n + EPOCH)[k];
  }

  /** A tree's value in a value context (a range there is #VALUE!). */
  function ev(n) {
    switch (n.k) {
      case 'lit':
        return n.v;
      case 'ref':
        return cellValue(n.c, n.r);
      case 'range':
        return fail('#VALUE!');
      case 'name':
        return fail('#NAME?');
      case 'neg': {
        const v = ev(n.a);
        if (n.op === '+') return v;
        const x = toNum(v);
        return isError(x) ? x : x === 0 ? 0 : -x;
      }
      case 'pct': {
        const x = toNum(ev(n.a));
        return isError(x) ? x : x / 100;
      }
      case 'fn': {
        const f = FUNCTIONS[n.name];
        return f === undefined || !Object.hasOwn(FUNCTIONS, n.name) ? fail('#NAME?') : f(n.args);
      }
      case 'bin':
        return binary(n.op, ev(n.a), ev(n.b));
    }
    throw new Error('no node ' + n.k);
  }
  function binary(op, a, b) {
    if (op === '&') {
      const s = toText(a);
      if (isError(s)) return s;
      const t = toText(b);
      return isError(t) ? t : s + t;
    }
    if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
      if (isError(a)) return a;
      if (isError(b)) return b;
      const o = order(a, b);
      return op === '=' ? o === 0 : op === '<>' ? o !== 0 : op === '<' ? o < 0 : op === '>' ? o > 0 : op === '<=' ? o <= 0 : o >= 0;
    }
    const x = toNum(a);
    if (isError(x)) return x;
    const y = toNum(b);
    if (isError(y)) return y;
    if (op === '+') return fin(x + y);
    if (op === '-') return fin(x - y);
    if (op === '*') return fin(x * y);
    if (op === '/') return y === 0 ? fail('#DIV/0!') : fin(x / y);
    if (x === 0 && y === 0) return fail('#NUM!');
    if (x === 0 && y < 0) return fail('#DIV/0!');
    const p = Math.pow(x, y);
    return Number.isNaN(p) ? fail('#NUM!') : fin(p);
  }

  sheet.valueOf = (ref) => {
    const { c, r } = cellOf(ref);
    return cellValue(c, r);
  };
  sheet.isCircular = (ref) => {
    const { c, r } = cellOf(ref);
    const x = at.get(keyOf(c, r));
    return x !== undefined && circular.has(x);
  };
  return sheet;
}

// ---------------------------------------------------------------- dates (proleptic Gregorian day numbers, 1970 = 0)

function daysFromCivil(y, m, d) {
  y -= m <= 2 ? 1 : 0;
  const era = Math.floor(y / 400);
  const yoe = y - era * 400;
  const doy = Math.floor((153 * (m + (m > 2 ? -3 : 9)) + 2) / 5) + d - 1;
  const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy;
  return era * 146097 + doe - 719468;
}

function civilFromDays(z) {
  z += 719468;
  const era = Math.floor(z / 146097);
  const doe = z - era * 146097;
  const yoe = Math.floor((doe - Math.floor(doe / 1460) + Math.floor(doe / 36524) - Math.floor(doe / 146096)) / 365);
  const doy = doe - (365 * yoe + Math.floor(yoe / 4) - Math.floor(yoe / 100));
  const mp = Math.floor((5 * doy + 2) / 153);
  const d = doy - Math.floor((153 * mp + 2) / 5) + 1;
  const m = mp + (mp < 10 ? 3 : -9);
  return [yoe + era * 400 + (m <= 2 ? 1 : 0), m, d];
}

/** Serial 0's day number: the thirtieth of December 1899, so serial 61 is the first of March 1900, as in Excel. */
const EPOCH = daysFromCivil(1899, 12, 30);

// ---------------------------------------------------------------- answers

/** A value as values.txt writes it: a number in JavaScript's shortest form, text as a JSON string, TRUE, FALSE or an error code. */
export function formatValue(v) {
  if (isError(v)) return v.e;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'string') return JSON.stringify(v);
  if (v === null) return '0';
  return String(v === 0 ? 0 : v);
}

/** Every formula cell of workbook.txt and its value, in file order: [[ref, values.txt's text]]. */
export function evaluateWorkbook(text) {
  const cells = parseWorkbook(text);
  const sheet = makeSheet(cells);
  return cells.filter((x) => x.content.startsWith('=')).map((x) => [x.ref, formatValue(sheet.valueOf(x.ref))]);
}
