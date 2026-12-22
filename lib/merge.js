// Three-way merge for the org chart JSON.
// base: the copy this tab last had from the sheet. mine: this tab's copy now. theirs: the sheet now.
// Changes on either side since base are kept. When both sides changed the same field, mine wins.
// Lists of objects with an id (sides, groups, roles, seats, steps) merge item by item, so adds,
// deletes, moves and reorders from both sides survive. An item one side deleted and the other side
// edited is kept, so nobody's edit is lost.

const json = v => JSON.stringify(v);
const same = (a, b) => json(a) === json(b);
const copy = v => v === undefined ? undefined : JSON.parse(json(v));
const isObj = v => !!v && typeof v === 'object' && !Array.isArray(v);
const hasId = v => isObj(v) && v.id != null && v.id !== '';

// Every object with an id that sits in a list: id -> { obj, loc }. loc names the list by its nearest
// ancestor with an id plus the keys below it, so a list keeps its name when its parent moves.
function index(root) {
  const map = new Map();
  (function walk(v, owner, rel) {
    if (Array.isArray(v)) {
      v.forEach(x => {
        if (hasId(x)) { const key = String(x.id); if (!map.has(key)) map.set(key, { obj: x, loc: owner + '|' + rel }); walk(x, key, ''); }
        else walk(x, owner, rel + '[]');
      });
    } else if (isObj(v)) {
      Object.keys(v).forEach(k => walk(v[k], owner, rel + '/' + k));
    }
  })(root, '', '');
  return map;
}

export function merge3(base, mine, theirs) {
  const ctx = { b: index(base), m: index(mine), t: index(theirs) };
  const out = mergeValue(base, mine, theirs, ctx);
  dedupe(out, new Set());
  return out;
}

// Objects and id lists are always walked, never taken whole, because an item moved in from
// another list can carry the other side's edits.
function mergeValue(b, m, t, ctx) {
  if (isObj(m) && isObj(t)) {
    const bo = isObj(b) ? b : {};
    const res = {};
    const keys = [...Object.keys(m), ...Object.keys(t).filter(k => !(k in m)), ...Object.keys(bo).filter(k => !(k in m) && !(k in t))];
    keys.forEach(k => { const v = mergeValue(bo[k], m[k], t[k], ctx); if (v !== undefined) res[k] = v; });
    return res;
  }
  if (Array.isArray(m) && Array.isArray(t)) {
    const ba = Array.isArray(b) ? b : [];
    const all = [...ba, ...m, ...t];
    if (all.length && all.every(hasId)) return mergeList(ba, m, t, ctx);
  }
  if (same(m, b)) return copy(t);
  return copy(m);
}

function mergeList(b, m, t, ctx) {
  const byId = a => new Map(a.map(x => [String(x.id), x]));
  const B = byId(b), M = byId(m), T = byId(t);
  const kept = new Map();
  const ids = new Set([...B.keys(), ...M.keys(), ...T.keys()]);
  const movedByMe = id => ctx.m.has(id) && ctx.b.has(id) && ctx.m.get(id).loc !== ctx.b.get(id).loc;
  const baseOf = id => B.get(id) || (ctx.b.get(id) || {}).obj;
  ids.forEach(id => {
    const inB = B.has(id), inM = M.has(id), inT = T.has(id);
    if (inM && inT) { kept.set(id, mergeValue(baseOf(id), M.get(id), T.get(id), ctx)); return; }
    if (inM) {
      const mi = M.get(id);
      if (ctx.t.has(id)) {
        // Theirs has it in another list.
        if (inB) return; // they moved it out of here and I didn't move it: it lives where they put it
        kept.set(id, mergeValue(baseOf(id), mi, ctx.t.get(id).obj, ctx)); // I moved it here; mine wins on place
        return;
      }
      // Theirs deleted it (or never had it).
      const was = baseOf(id);
      if (was !== undefined && same(mi, was)) return; // untouched by me: their delete stands
      kept.set(id, copy(mi));
      return;
    }
    if (inT) {
      const ti = T.get(id);
      if (ctx.m.has(id)) {
        // Mine has it in another list.
        if (inB) return; // I moved it out of here
        if (movedByMe(id)) return; // we both moved it: mine wins on place
        kept.set(id, mergeValue(baseOf(id), ctx.m.get(id).obj, ti, ctx)); // they moved it here
        return;
      }
      // I deleted it (or never had it).
      const was = baseOf(id);
      if (was !== undefined && same(ti, was)) return; // untouched by them: my delete stands
      kept.set(id, copy(ti));
    }
  });
  return order(b, m, t, kept);
}

// Mine's order wins if I reordered; otherwise theirs. Items only the other side has go after the
// item they followed there.
function order(b, m, t, kept) {
  const rel = (a, other) => { const s = new Set(other.map(x => String(x.id))); return a.map(x => String(x.id)).filter(id => s.has(id)); };
  const iReordered = !same(rel(m, b), rel(b, m));
  const first = iReordered ? m : t, second = iReordered ? t : m;
  const seq = first.map(x => String(x.id)).filter(id => kept.has(id));
  const add = list => {
    let prev = null;
    list.forEach(x => {
      const id = String(x.id);
      if (!kept.has(id)) return;
      if (!seq.includes(id)) {
        const at = prev === null ? 0 : seq.indexOf(prev) + 1;
        seq.splice(at, 0, id);
      }
      prev = id;
    });
  };
  add(second);
  add(b);
  kept.forEach((_, id) => { if (!seq.includes(id)) seq.push(id); });
  return seq.map(id => kept.get(id));
}

// An id never shows twice: the first copy in reading order stays.
function dedupe(v, seen) {
  if (Array.isArray(v)) {
    for (let i = 0; i < v.length; i++) {
      const x = v[i];
      if (hasId(x)) {
        const key = String(x.id);
        if (seen.has(key)) { v.splice(i, 1); i--; continue; }
        seen.add(key);
      }
      dedupe(x, seen);
    }
  } else if (isObj(v)) {
    Object.keys(v).forEach(k => dedupe(v[k], seen));
  }
}
