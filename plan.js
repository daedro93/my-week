/*
 * plan.js: turns your plan file (my-week-plan.json) into the days the app shows.
 * The plan file is never part of this code: it lives in your OneDrive (Apps > My Week).
 *
 * In the plan file:
 *   - A step is { block, time, text, es }.
 *   - { "use": "schoolMorning" } drops in a shared piece from "pieces".
 *     Extra fields on it ("at", "note", "block") become values for that piece.
 *   - {name} is filled from values: the step's, then the day's, then the top "values".
 *     Spanish uses name_es when there is one. {name|short} drops " AM" / " PM".
 *   - "meal": "breakfast" | "lunch" | "dinner" | "snack" | "complement" marks a meal step. {meal} in its text becomes the
 *     meal assigned to that day in the Food tab, and the step links to its recipe.
 */
(function (root) {
  var ORDER = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'];
  var SHORT = { monday: 'Mon', tuesday: 'Tue', wednesday: 'Wed', thursday: 'Thu', friday: 'Fri', saturday: 'Sat', sunday: 'Sun' };

  function PlanError(msg) { var e = new Error(msg); e.plan = true; return e; }
  function str(v) { return typeof v === 'string' ? v : ''; }

  // Look a name up through the scopes (step values first, then day, then top).
  function lookup(scopes, key, es) {
    for (var i = 0; i < scopes.length; i++) {
      var s = scopes[i];
      if (es && s[key + '_es'] != null) return String(s[key + '_es']);
      if (s[key] != null) return String(s[key]);
    }
    return null;
  }

  function fill(text, scopes, es, depth) {
    depth = depth || 0;
    return str(text).replace(/\{(\w+)(\|short)?\}/g, function (all, key, short) {
      var v = lookup(scopes, key, es);
      if (v == null) return all;                       // unknown: leave it so you can see it
      if (depth < 5) v = fill(v, scopes, es, depth + 1);
      if (short) v = v.replace(/ ?(AM|PM)$/i, '');
      return v;
    });
  }

  function valuesOf(item) {
    var v = {};
    for (var k in item) if (k !== 'use' && Object.prototype.hasOwnProperty.call(item, k)) v[k] = item[k];
    return v;
  }

  function expandSteps(list, scopes, pieces, out, depth, where) {
    if (!Array.isArray(list)) throw PlanError(where + ': steps must be a list.');
    if (depth > 5) throw PlanError(where + ': pieces use each other too deeply.');
    list.forEach(function (item, i) {
      if (!item || typeof item !== 'object') throw PlanError(where + ', step ' + (i + 1) + ' is not a step.');
      if (item.use) {
        var piece = pieces[item.use];
        if (!piece) throw PlanError(where + ': there is no piece called "' + item.use + '".');
        expandSteps(piece, [valuesOf(item)].concat(scopes), pieces, out, depth + 1, where + ' > ' + item.use);
      } else {
        if (!item.text) throw PlanError(where + ', step ' + (i + 1) + ' has no text.');
        var meal = /^(breakfast|lunch|dinner|snack|complement)$/.test(item.meal) ? item.meal : undefined;
        out.push({
          meal: meal,                                   // a meal step: the app shows the assigned meal and its recipe
          block: fill(item.block, scopes, false),
          time: fill(item.time, scopes, false),
          text: fill(item.text, scopes, false),
          es: fill(item.es || item.text, scopes, true)
        });
      }
    });
    return out;
  }

  // plan file (parsed JSON) -> what the app draws. Throws an Error with a plain message if something is off.
  function expand(p) {
    if (!p || typeof p !== 'object' || p.format !== 'my-week-plan/1') {
      throw PlanError('This is not a My Week plan file.');
    }
    var top = p.values || {}, pieces = p.pieces || {}, days = {};
    if (!p.days) throw PlanError('The plan file has no days.');
    ORDER.forEach(function (d) {
      var day = p.days[d];
      if (!day) throw PlanError('The plan file is missing ' + d + '.');
      days[d] = expandSteps(day.steps, [day.values || {}, top], pieces, [], 0, d);
    });
    var week = (p.week || []).map(function (r) {
      var scopes = [(p.days[r.day] || {}).values || {}, top];
      return {
        day: SHORT[r.day] || str(r.day),
        plan: fill(r.plan, scopes, false), plan_es: fill(r.es || r.plan, scopes, true),
        night: fill(r.night, scopes, false), night_es: fill(r.night_es || r.night, scopes, true)
      };
    });
    return {
      name: str(p.name) || 'My Week',
      openOn: p.openOn === 'today' ? 'today' : 'monday',
      markToday: !!p.markToday,
      order: ORDER.slice(),
      days: days,
      week: week,
      rules: Array.isArray(p.rules) ? p.rules : [],
      tabs: p.tabs || {},
      shopping: p.shopping || { stores: [] }
    };
  }

  root.MyWeekPlan = { expand: expand, ORDER: ORDER };
})(typeof window !== 'undefined' ? window : globalThis);
