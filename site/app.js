/* Kurswahl-Planer Abitur 2028 – gleiche Logik wie die Excel-Tabelle (scripts/build_planer.py) */
(function () {
  "use strict";

  const F = window.KW_FAECHER;
  const BY = Object.fromEntries(F.map(f => [f.name, f]));
  const CORE = new Set(["Deutsch", "Mathematik", "Fremdsprache", "Naturwissenschaft"]);
  const STORE = "kurswahl-2028";

  const EMPTY = () => ({ lf: ["", "", ""], mdl: ["", ""], rel: "", kumu: "", fsnw: ["", "", ""], wahl: ["", "", "", ""], ang: null });
  const EXAMPLE = { lf: ["Mathematik", "Physik", "Biologie"], mdl: ["Deutsch", "Ethik"], rel: "Ethik", kumu: "Musik",
                    fsnw: ["Englisch", "", ""], wahl: ["Vertiefungskurs Mathematik", "", "", ""] };

  let state = EMPTY();

  // ---------- Speicher ----------
  function defaultAng() { return Object.fromEntries(F.map(f => [f.name, f.ang])); }
  function load() {
    const fromHash = readHash();
    let saved = null;
    try { saved = JSON.parse(localStorage.getItem(STORE) || "null"); } catch (e) { saved = null; }
    state = Object.assign(EMPTY(), saved || {}, fromHash || {});
    state.ang = Object.assign(defaultAng(), (saved && saved.ang) || {});
    // nur bekannte Fächer übernehmen
    const pad = (a, n) => Array.from({ length: n }, (_, k) => (Array.isArray(a) ? a[k] : "") || "");
    state.lf = pad(state.lf, 3); state.mdl = pad(state.mdl, 2); state.fsnw = pad(state.fsnw, 3); state.wahl = pad(state.wahl, 4);
    const clean = v => (BY[v] ? v : "");
    state.lf = state.lf.map(clean); state.mdl = state.mdl.map(clean); state.fsnw = state.fsnw.map(clean);
    state.wahl = state.wahl.map(clean); state.rel = clean(state.rel); state.kumu = clean(state.kumu);
  }
  function save() {
    try { localStorage.setItem(STORE, JSON.stringify(state)); } catch (e) { /* kein Speicher verfügbar */ }
  }
  function readHash() {
    if (!location.hash.startsWith("#w=")) return null;
    try {
      const d = JSON.parse(decodeURIComponent(location.hash.slice(3)));
      history.replaceState(null, "", location.pathname + location.search);
      return d;
    } catch (e) { return null; }
  }

  // ---------- Rechnen ----------
  const afOf = n => (BY[n] ? BY[n].af : "");
  const catOf = n => (BY[n] ? BY[n].cat : "");

  function compute(s) {
    const lf = s.lf.filter(Boolean), mdl = s.mdl.filter(Boolean);
    const slots3 = [s.rel, s.kumu, ...s.fsnw, ...s.wahl];
    const wirtLF = lf.includes("Wirtschaft");

    const rows = F.map(f => {
      const J = lf.includes(f.name), K = mdl.includes(f.name), L = slots3.includes(f.name);
      const M = s.fsnw.includes(f.name), N = s.kumu === f.name;
      const geoGK = f.name === "Geographie" || f.name === "Gemeinschaftskunde";
      let kurse;
      if (J) kurse = 4;
      else if (f.cat === "BLL" || f.cat === "AG") kurse = 0;
      else if (geoGK) kurse = (K || L) ? 4 : (wirtLF ? 1 : 2);
      else if (f.cat === "Seminarkurs") kurse = L ? 2 : 0;
      else kurse = (f.auto || K || L) ? 4 : 0;
      const std = J ? 5 : f.cat === "AG" ? (L ? f.std : 0) : kurse * f.std / 4;
      const anr = J ? 4 : Math.max(
        (["Deutsch", "Mathematik", "Geschichte"].includes(f.name) && kurse > 0) ? 4 : 0,
        geoGK ? (K ? 4 : (wirtLF ? 1 : 2)) : 0,
        N ? 2 : 0, M ? 4 : 0, (K && f.cat !== "BLL") ? 4 : 0);
      let rolle = "";
      if (f.cat === "BLL" && K) rolle = "Besondere Lernleistung (statt mündl. Prüfung)";
      else if (J) rolle = "Leistungsfach";
      else if (f.cat === "AG" && L) rolle = "Arbeitsgemeinschaft";
      else if (f.cat === "Seminarkurs" && kurse > 0) rolle = "Seminarkurs (2 Halbjahre)";
      else if (kurse > 0) rolle = `Basisfach (${String(f.std).replace(".", ",")} Std.)`;
      if (K && f.cat !== "BLL") rolle += " + mündlich";
      return { f, J, K, kurse, std, anr, rolle };
    });

    // Schritt 1
    const nLF = lf.length, distinctLF = new Set(lf).size;
    const core = lf.filter(n => CORE.has(catOf(n))).length;
    const fD = !lf.includes("Deutsch"), fM = !lf.includes("Mathematik");
    const covLF = new Set(lf.map(afOf));
    const cov1 = { I: covLF.has("I") || fD, II: covLF.has("II"), III: covLF.has("III") || fM };
    const nOpen = 3 - (cov1.I + cov1.II + cov1.III);
    const freeSlots = 2 - fD - fM;
    const step1 = nLF === 3 && distinctLF === 3 && core >= 2 && nOpen <= freeSlots;

    // Prüfungsfächer
    const exams = [...lf, ...mdl];
    const examAF = new Set(exams.map(afOf));
    const cover = { I: examAF.has("I"), II: examAF.has("II"), III: examAF.has("III") };
    const distinct5 = new Set(exams).size;

    const sumOf = (pred, key) => rows.filter(pred).reduce((a, r) => a + r[key], 0);
    const nFS = rows.filter(r => r.f.cat === "Fremdsprache" && r.anr >= 4).length;
    const nNW = rows.filter(r => r.f.cat === "Naturwissenschaft" && r.anr >= 4).length;
    const nSub = rows.filter(r => (r.f.cat === "NwT" || r.f.cat === "Informatik") && r.anr >= 4).length;
    const fsnwOK = nFS >= 1 && nNW >= 1 && (nFS >= 2 || nNW + Math.min(nSub, 1) >= 2);
    const need3 = Math.max(nFS, 1) < 2 && Math.max(nNW, 1) + Math.min(nSub, 1) < 2;
    const fsnwMissing = [];
    if (nFS === 0) fsnwMissing.push("eine Fremdsprache");
    if (nNW === 0) fsnwMissing.push("eine Naturwissenschaft (Biologie, Chemie oder Physik)");
    if (need3) fsnwMissing.push("eine zweite Fremdsprache oder eine zweite Naturwissenschaft, NwT oder Informatik");

    const avgStd = sumOf(() => true, "std");
    const kurse = sumOf(() => true, "kurse");
    const basis = sumOf(r => !r.J, "kurse");
    const anr = sumOf(() => true, "anr");
    const notOffered = rows.filter(r => (r.kurse > 0 || r.rolle) && !s.ang[r.f.name]).map(r => r.f.name);
    const relOK = rows.some(r => r.f.cat === "Religion/Ethik" && r.kurse > 0);
    const kumuOK = sumOf(r => r.f.cat === "Kunst/Musik", "anr") >= 2;
    const mdlBad = mdl.filter(n => BY[n].mdl === "nein");
    const mdlCond = mdl.filter(n => BY[n].mdl === "bedingt");
    const lfCond = lf.filter(n => BY[n].lf === "bedingt");
    const nBLL = mdl.filter(n => catOf(n) === "BLL").length;
    const fmt = x => (Math.round(x * 10) / 10).toString().replace(".", ",");
    const hintList = ns => ns.map(n => `${n}: ${BY[n].hint}`).join(" · ");

    const checks = [
      ["Drei verschiedene Leistungsfächer", nLF === 3 && distinctLF === 3 ? "ok" : "err",
        nLF < 3 ? `Noch ${3 - nLF} Leistungsfach${3 - nLF > 1 ? "fächer" : ""} auswählen` : distinctLF < 3 ? "Ein Fach ist doppelt gewählt" : ""],
      ["Mindestens zwei LF aus Deutsch, Mathe, Fremdsprache oder Naturwissenschaft", core >= 2 ? "ok" : "err",
        `Aktuell ${core} deiner Leistungsfächer aus dieser Gruppe`],
      ["Deutsch und Mathematik sind Prüfungsfächer", !exams.includes("Deutsch") || !exams.includes("Mathematik") ? "err" : "ok",
        [!exams.includes("Deutsch") && "Deutsch", !exams.includes("Mathematik") && "Mathematik"].filter(Boolean).map(x => `${x} fehlt noch`).join(", ")],
      ["Alle drei Aufgabenfelder in den Prüfungsfächern", cover.I && cover.II && cover.III ? "ok" : "err",
        ["I", "II", "III"].filter(a => !cover[a]).map(a => `Aufgabenfeld ${a} fehlt`).join(", ")],
      ["Zwei verschiedene mündliche Fächer, keins davon Leistungsfach", mdl.length === 2 && distinct5 === 5 ? "ok" : "err",
        mdl.length < 2 ? `Noch ${2 - mdl.length} mündliche${2 - mdl.length > 1 ? "" : "s"} Fach wählen` : distinct5 < 5 ? "Ein mündliches Fach ist doppelt oder schon Leistungsfach" : ""],
      ["Mündliche Fächer sind zulässig", mdlBad.length ? "err" : mdlCond.length ? "warn" : "ok",
        mdlBad.length ? `${mdlBad.join(", ")} kann nicht mündlich geprüft werden` : mdlCond.length ? "Voraussetzung prüfen – " + hintList(mdlCond) : ""],
      ["Höchstens eine besondere Lernleistung", nBLL <= 1 ? "ok" : "err",
        nBLL === 1 ? "Ersetzt eine mündliche Prüfung und zählt 4-fach in Block II" : nBLL > 1 ? "Nur eine mündliche Prüfung darf ersetzt werden" : ""],
      ["Voraussetzungen der Leistungsfächer", lfCond.length ? "warn" : "ok",
        lfCond.length ? hintList(lfCond) : "Fremdsprachen als Leistungsfach müssen spätestens ab Klasse 8 begonnen sein"],
      ["Je 4 Kurse in einer Fremdsprache und einer Naturwissenschaft, dazu eine zweite", fsnwOK ? "ok" : "err",
        fsnwOK ? "" : "Es fehlt noch: " + fsnwMissing.join("; ")],
      ["Religionslehre oder Ethik belegt", relOK ? "ok" : "err", relOK ? "" : "Wähl bei „Religionslehre oder Ethik“ eins aus"],
      ["Bildende Kunst oder Musik belegt", kumuOK ? "ok" : "err", kumuOK ? "" : "Wähl bei „Bildende Kunst oder Musik“ eins aus"],
      ["Im Schnitt mindestens 32 Wochenstunden", avgStd >= 32 ? "ok" : "err",
        `Ø ${fmt(avgStd)} Stunden` + (avgStd < 32 ? ` – es fehlen ${fmt(32 - avgStd)}, wähl ein weiteres Fach` : "")],
      ["Mindestens 30 Kurse in Basisfächern", basis >= 30 ? "ok" : "err",
        `${basis} Basiskurse` + (basis < 30 ? ` – es fehlen ${30 - basis}` : "")],
      ["Höchstens 40 Pflichtkurse für Block I", anr <= 40 ? "ok" : "err",
        anr <= 40 ? `${anr} Pflichtkurse – die übrigen ${40 - anr} suchst du dir am Ende selbst aus` : `${anr} Pflichtkurse sind zu viele – wähl ein anderes mündliches Fach`],
      ["Alle Fächer an deiner Schule angeboten", notOffered.length ? "warn" : "ok",
        notOffered.length ? `Laut „Meine Schule“ nicht angeboten: ${notOffered.join(", ")}` : ""],
    ];

    return { rows, nLF, distinctLF, core, fD, fM, cov1, nOpen, freeSlots, step1, cover, checks,
             fsnwOK, fsnwMissing, nFSmiss: nFS === 0, nNWmiss: nNW === 0, need3, avgStd, kurse, basis, anr, fmt };
  }

  // ---------- Kombinationen ----------
  const LF_SUBJ = F.filter(f => f.lf !== "nein").map(f => f.name);
  const COMBOS = [];
  for (let a = 0; a < LF_SUBJ.length; a++)
    for (let b = a + 1; b < LF_SUBJ.length; b++)
      for (let c = b + 1; c < LF_SUBJ.length; c++) {
        const t = [LF_SUBJ[a], LF_SUBJ[b], LF_SUBJ[c]];
        if (t.filter(n => CORE.has(catOf(n))).length < 2) continue;
        const fD = !t.includes("Deutsch"), fM = !t.includes("Mathematik");
        const cov = new Set(t.map(afOf)); if (fD) cov.add("I"); if (fM) cov.add("III");
        const open = ["I", "II", "III"].filter(x => !cov.has(x));
        const free = 2 - fD - fM;
        if (open.length > free) continue;
        COMBOS.push({ t, forced: [fD && "Deutsch", fM && "Mathematik"].filter(Boolean), needII: open.includes("II"), free: free - open.length,
                      cond: t.filter(n => BY[n].lf === "bedingt") });
      }
  // ---------- Anpassende Auswahl ----------
  const REL = ["Religionslehre", "Ethik"], KUMU = ["Bildende Kunst", "Musik"];
  const MDL_ALL = F.filter(f => f.mdl !== "nein").map(f => f.name);
  const FSNW_ALL = F.filter(f => ["Fremdsprache", "Naturwissenschaft", "NwT", "Informatik"].includes(f.cat)).map(f => f.name);
  const WAHL_ALL = F.filter(f => f.cat !== "BLL").map(f => f.name);
  const WAHL_FIRST = new Set(["Wahlbereich", "Spät-FS", "Seminarkurs", "AG"]);
  const clone = s => JSON.parse(JSON.stringify(s));
  const isBLL = n => catOf(n) === "BLL";

  // Fehlende Anforderungen der Prüfungsfächer (Deutsch, Mathe, Aufgabenfelder)
  function examNeeds(exams) {
    const af = new Set(exams.map(afOf)), needs = [];
    if (!exams.includes("Deutsch")) needs.push("Deutsch");
    if (!exams.includes("Mathematik")) needs.push("Mathematik");
    if (!af.has("I") && exams.includes("Mathematik") && !needs.includes("Deutsch")) needs.push("Aufgabenfeld I");
    if (!af.has("II")) needs.push("Aufgabenfeld II");
    if (!af.has("III") && !needs.includes("Mathematik")) needs.push("Aufgabenfeld III");
    return needs;
  }
  function examOK(lf, mdl) {
    const exams = [...lf, ...mdl];
    if (new Set(exams).size !== exams.length) return false;
    if (mdl.filter(isBLL).length > 1) return false;
    if (mdl.some(n => BY[n].mdl === "nein")) return false;
    const af = new Set(exams.map(afOf));
    return exams.includes("Deutsch") && exams.includes("Mathematik") && af.has("I") && af.has("II") && af.has("III");
  }
  // Lassen sich die leeren mündlichen Plätze noch regelgerecht füllen?
  function mdlFeasible(lf, mdl) {
    const filled = mdl.filter(Boolean), empty = mdl.length - filled.length;
    const pool = MDL_ALL.filter(n => !lf.includes(n) && !filled.includes(n));
    if (empty === 0) return examOK(lf, filled);
    if (empty === 1) return pool.some(a => examOK(lf, [...filled, a]));
    return pool.some((a, i) => pool.slice(i + 1).some(b => examOK(lf, [a, b])));
  }

  // Leistungsfächer: welche Fächer passen zu den schon gewählten?
  function lfOptions(i) {
    const others = state.lf.filter((v, k) => k !== i && v);
    const items = LF_SUBJ.map(n => {
      if (others.includes(n)) return { value: n, disabled: true, why: "schon gewählt" };
      const want = [...others, n];
      const ok = COMBOS.some(c => want.every(x => c.t.includes(x)));
      if (ok) return { value: n };
      let why = "passt mit keinem dritten Fach zusammen";
      const core = want.filter(x => CORE.has(catOf(x))).length;
      if (want.length - core >= 2) why = "höchstens ein LF außerhalb von Deutsch, Mathe, Fremdsprache und Naturwiss.";
      else if (want.length === 3 && !want.includes("Deutsch") && !want.includes("Mathematik"))
        why = "ohne Deutsch und Mathe muss ein LF gesellschaftswissenschaftlich sein";
      return { value: n, disabled: true, why };
    });
    return groupsFrom([
      ["Passt zu deiner Wahl", items.filter(x => !x.disabled)],
      ["Geht nicht zusammen mit " + others.join(" + "), items.filter(x => x.disabled)],
    ], others.length === 0);
  }

  // Mündliche Prüfungen: Pflichtfächer zuerst, Unmögliches ausgegraut
  function mdlOptions(i) {
    const lf = state.lf.filter(Boolean), other = state.mdl[1 - i];
    const full = lf.length === 3;
    const needsNow = full ? examNeeds([...lf, ...(other ? [other] : [])]) : [];
    const pflicht = [], af2 = [], weitere = [], bll = [], nein = [];
    for (const n of MDL_ALL) {
      if (lf.includes(n)) { nein.push({ value: n, disabled: true, why: "ist schon Leistungsfach" }); continue; }
      if (n === other) { nein.push({ value: n, disabled: true, why: "schon gewählt" }); continue; }
      if (full) {
        const slot = [...state.mdl]; slot[i] = n;
        if (!mdlFeasible(lf, slot)) {
          const rest = examNeeds([...lf, ...slot.filter(Boolean)]);
          const why = isBLL(n) && other && isBLL(other) ? "nur eine besondere Lernleistung erlaubt"
            : rest.length ? "dann bleibt kein Platz für " + rest.join(" und ") : "passt nicht zu deinen anderen Prüfungsfächern";
          nein.push({ value: n, disabled: true, why });
          continue;
        }
      }
      const item = { value: n };
      if (isBLL(n)) bll.push(item);
      else if (needsNow.includes(n)) pflicht.push(item);
      else if (needsNow.includes("Aufgabenfeld II") && afOf(n) === "II") af2.push(item);
      else weitere.push(item);
    }
    return groupsFrom([
      ["Pflicht für dich", pflicht],
      ["Deckt das fehlende Aufgabenfeld II ab", af2],
      [pflicht.length || af2.length ? "Weitere mögliche Fächer" : "Mögliche Fächer", weitere],
      ["Besondere Lernleistung (z. B. Seminarkurs, Jugend forscht)", bll],
      ["Nicht möglich", nein],
    ]);
  }

  // Wer deckt Religion/Ethik bzw. Kunst/Musik schon ab?
  function coveredBy(pair) {
    for (const n of pair) {
      if (state.lf.includes(n)) return { value: n, text: n, why: "Leistungsfach" };
      if (state.mdl.includes(n)) return { value: n, text: n, why: "mündliches Prüfungsfach" };
    }
    return null;
  }

  const missingCount = s => { const r = compute(s); return (r.nFSmiss ? 1 : 0) + (r.nNWmiss ? 1 : 0) + (r.need3 ? 1 : 0); };

  // Fremdsprache / Naturwissenschaft: nur zeigen, was wirklich noch fehlt
  function fsnwInfo(i) {
    const base = clone(state); base.fsnw[i] = "";
    const before = missingCount(base);
    const taken = new Set([...state.lf, ...state.mdl, ...state.fsnw.filter((v, k) => k !== i)].filter(Boolean));
    const help = [], noHelp = [];
    for (const n of FSNW_ALL) {
      if (taken.has(n)) { noHelp.push({ value: n, disabled: true, why: state.lf.includes(n) ? "ist Leistungsfach" : state.mdl.includes(n) ? "ist mündliches Prüfungsfach" : "schon gewählt" }); continue; }
      const t = clone(base); t.fsnw[i] = n;
      if (missingCount(t) < before) help.push({ value: n });
      else noHelp.push({ value: n, disabled: true, why: before === 0 ? "nicht nötig" : "hilft hier nicht weiter" });
    }
    return { before, groups: groupsFrom([["Fehlt dir noch", help], ["Nicht nötig – bei Bedarf unter „Weitere Fächer“", noHelp]]) };
  }

  // Weitere Fächer: schon Belegtes ausblenden
  function wahlOptions(i) {
    const r = compute(state);
    const own = state.wahl[i];
    const belegt = new Map();
    r.rows.forEach(x => { if (x.kurse > 0 && x.f.name !== own && !["Geographie", "Gemeinschaftskunde"].includes(x.f.name)) belegt.set(x.f.name, x.J ? "ist Leistungsfach" : "ist schon belegt"); });
    state.wahl.forEach((v, k) => { if (v && k !== i) belegt.set(v, "schon gewählt"); });
    const relTaken = REL.find(n => belegt.has(n));
    if (relTaken) REL.forEach(n => { if (n !== relTaken && n !== own) belegt.set(n, `du hast schon ${relTaken}`); });
    const first = [], rest = [], nein = [];
    for (const n of WAHL_ALL) {
      if (belegt.has(n)) { nein.push({ value: n, disabled: true, why: belegt.get(n) }); continue; }
      const item = { value: n };
      if (n === "Geographie" || n === "Gemeinschaftskunde") item.extra = "auf 4 Halbjahre erweitern";
      (WAHL_FIRST.has(catOf(n)) ? first : rest).push(item);
    }
    return groupsFrom([["Wahlbereich und Extras", first], ["Weitere Fächer", rest], ["Schon belegt", nein]]);
  }

  // Ungültig gewordene Eingaben bereinigen
  let notices = [];
  function normalize() {
    const out = [];
    const drop = (where, k, why) => { const v = where === "rel" || where === "kumu" ? state[where] : state[where][k];
      if (where === "rel" || where === "kumu") state[where] = ""; else state[where][k] = "";
      if (why) out.push(`${v} ${why}`); };
    state.lf.forEach((v, k) => { if (v && state.lf.indexOf(v) !== k) drop("lf", k); });
    state.mdl.forEach((v, k) => {
      if (!v) return;
      if (state.lf.includes(v)) drop("mdl", k, "ist jetzt Leistungsfach und wurde als mündliches Fach entfernt.");
      else if (state.mdl.indexOf(v) !== k) drop("mdl", k);
    });
    for (const [key, pair] of [["rel", REL], ["kumu", KUMU]]) {
      const cov = coveredBy(pair);
      if (cov && state[key] && state[key] !== cov.value) drop(key, 0, `wurde entfernt, weil ${cov.value} das schon abdeckt.`);
      else if (cov) state[key] = "";
    }
    state.fsnw.forEach((v, k) => {
      if (!v) return;
      if (state.lf.includes(v) || state.mdl.includes(v)) drop("fsnw", k, "ist jetzt Prüfungsfach und wurde aus „Fremdsprache oder Naturwissenschaft“ entfernt.");
      else if (state.fsnw.indexOf(v) !== k) drop("fsnw", k);
    });
    const fixed = new Set([...state.lf, ...state.mdl, state.rel, state.kumu, ...state.fsnw, ...F.filter(f => f.auto && !["Geographie", "Gemeinschaftskunde"].includes(f.name)).map(f => f.name)].filter(Boolean));
    state.wahl.forEach((v, k) => {
      if (!v) return;
      if (fixed.has(v)) drop("wahl", k, "ist schon belegt und wurde aus „Weitere Fächer“ entfernt.");
      else if (state.wahl.indexOf(v) !== k) drop("wahl", k);
    });
    return out;
  }

  // ---------- Darstellung ----------
  const $ = id => document.getElementById(id);
  const el = (tag, attrs = {}, ...kids) => {
    const n = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (k === "class") n.className = v; else if (k === "text") n.textContent = v;
      else if (k.startsWith("on")) n.addEventListener(k.slice(2), v); else if (v !== false && v != null) n.setAttribute(k, v === true ? "" : v);
    }
    kids.flat().forEach(k => k != null && n.append(k));
    return n;
  };
  const optText = it => it.value + (it.extra ? ` (${it.extra})` : "") + (it.disabled && it.why ? ` – ${it.why}` : "")
    + (!it.disabled && !state.ang[it.value] ? " (nicht angeboten)" : "");
  // Gruppen ohne Einträge weglassen; Angebotenes zuerst
  function groupsFrom(list, flat) {
    const sortOffered = items => [...items].sort((a, b) => (state.ang[b.value] ? 1 : 0) - (state.ang[a.value] ? 1 : 0));
    const g = list.filter(([, items]) => items.length).map(([label, items]) => ({ label, items: items[0] && !items[0].disabled ? sortOffered(items) : items }));
    if (flat && g.length === 1) g[0].label = "";
    return g;
  }

  function buildSelect(id, groups, value, placeholder, onChange, opts = {}) {
    const sel = el("select", { id, disabled: !!opts.disabled, "aria-describedby": opts.describedby || null });
    if (opts.locked) { sel.append(el("option", { value: opts.locked.value, text: opts.locked.text })); sel.disabled = true; return sel; }
    sel.append(el("option", { value: "", text: placeholder }));
    for (const g of groups) {
      const parent = g.label ? el("optgroup", { label: g.label }) : sel;
      g.items.forEach(it => parent.append(el("option", { value: it.value, text: optText(it), disabled: !!it.disabled && it.value !== value })));
      if (g.label) sel.append(parent);
    }
    // aktueller Wert, auch wenn er in keiner Gruppe steht (z. B. aus einem geteilten Link)
    if (value && ![...sel.options].some(o => o.value === value)) sel.append(el("option", { value, text: value }));
    sel.value = value || "";
    sel.addEventListener("change", e => { onChange(e.target.value); change(); });
    return sel;
  }

  function slotLabel(v) { return v ? (afOf(v) === "–" ? "kein Aufgabenfeld" : `Aufgabenfeld ${afOf(v)}`) : ""; }

  function renderSlots() {
    const lfRow = $("lf-slots"); lfRow.replaceChildren();
    state.lf.forEach((v, i) => {
      const sel = buildSelect(`lf${i}`, lfOptions(i), v, `${i + 1}. Leistungsfach`, x => { state.lf[i] = x; });
      lfRow.append(el("div", { class: "slot", "data-af": afOf(v) },
        el("label", { class: "sr-only", for: `lf${i}`, text: `Leistungsfach ${i + 1}` }), el("span", { class: "slot-af", "aria-hidden": "true", text: slotLabel(v) }), sel));
    });
    const mRow = $("mdl-slots"); mRow.replaceChildren();
    state.mdl.forEach((v, i) => {
      const sel = buildSelect(`mdl${i}`, mdlOptions(i), v, `${i + 1}. mündlich`, x => { state.mdl[i] = x; });
      mRow.append(el("div", { class: "slot", "data-af": afOf(v) },
        el("label", { class: "sr-only", for: `mdl${i}`, text: `Mündliches Prüfungsfach ${i + 1}` }), el("span", { class: "slot-af", "aria-hidden": "true", text: slotLabel(v) }), sel));
    });
    document.querySelectorAll(".slot select").forEach(s => { s.classList.toggle("empty", !s.value); s.classList.toggle("long", s.value.length > 14 && s.value.length <= 24); s.classList.toggle("xlong", s.value.length > 24); });
  }

  function renderBasis(r) {
    const gPflicht = $("basis-form"), gWahl = $("wahl-form");
    gPflicht.replaceChildren(); gWahl.replaceChildren();
    let g = gPflicht;
    const field = (id, label, hint, groups, val, set, opts = {}) => {
      const hintId = hint ? id + "-hint" : null;
      const sel = buildSelect(id, groups, val, opts.placeholder || "–", set, { ...opts, describedby: hintId });
      sel.classList.toggle("filled", !!val || !!opts.locked);
      g.append(el("div", { class: "form-field" + (opts.locked || opts.disabled ? " is-locked" : "") },
        el("label", { for: id, text: label }), sel, hint ? el("span", { class: "hint", id: hintId, text: hint }) : null));
    };
    const relCov = coveredBy(REL), kumuCov = coveredBy(KUMU);
    field("rel", "Religionslehre oder Ethik", relCov ? `Schon erfüllt: ${relCov.value} ist dein ${relCov.why}.` : "Pflicht über 4 Halbjahre",
      groupsFrom([["", REL.map(n => ({ value: n }))]], true), state.rel, x => { state.rel = x; }, { locked: relCov });
    field("kumu", "Bildende Kunst oder Musik", kumuCov ? `Schon erfüllt: ${kumuCov.value} ist dein ${kumuCov.why}.` : "Pflicht, 2 Kurse zählen fürs Abitur",
      groupsFrom([["", KUMU.map(n => ({ value: n }))]], true), state.kumu, x => { state.kumu = x; }, { locked: kumuCov });
    const noFsnw = clone(state); noFsnw.fsnw = ["", "", ""];
    const noLF = !state.lf.some(Boolean);
    const filledUpTo = Math.max(0, ...state.fsnw.map((v, k) => (v ? k + 1 : 0)));
    const shown = noLF ? Math.max(1, filledUpTo) : Math.max(1, missingCount(noFsnw), filledUpTo);
    state.fsnw.slice(0, shown).forEach((v, i) => {
      const info = fsnwInfo(i);
      const none = (info.before === 0 || noLF) && !v;
      const hint = noLF && !v ? "Erst die Leistungsfächer wählen – dann siehst du hier, was noch fehlt."
        : none ? "Nicht nötig – durch deine anderen Fächer schon erfüllt."
        : v && info.before === 0 ? "Wird nicht mehr gebraucht. Leeren oder unter „Weitere Fächer“ wählen."
        : !v && i === 0 ? "Wähl ein Fach aus der Gruppe „Fehlt dir noch“." : "";
      field(`fsnw${i}`, `Fremdsprache oder Naturwissenschaft ${i + 1}`, hint, info.groups, v, x => { state.fsnw[i] = x; },
        { disabled: none, placeholder: none && !noLF ? "nicht nötig" : "–" });
    });
    const lack = [];
    if (state.lf.some(Boolean)) {
      if (r.avgStd < 32) lack.push(`${r.fmt(32 - r.avgStd)} Wochenstunden`);
      if (r.basis < 30) lack.push(`${30 - r.basis} Basiskurse`);
    }
    g = gWahl;
    state.wahl.forEach((v, i) => field(`wahl${i}`, `Weiteres Fach ${i + 1}`,
      i === 0 ? (lack.length ? `Dir fehlen noch ${lack.join(" und ")}.` : "Wahlbereich, Seminarkurs, AG oder freiwillige Fächer") : "",
      wahlOptions(i), v, x => { state.wahl[i] = x; }));
  }

  function renderResult(r) {
    document.querySelectorAll(".field").forEach(n => {
      const a = n.dataset.af, on = r.cover[a];
      n.classList.toggle("on", on); n.classList.toggle("off", !on && state.lf.some(Boolean));
    });

    const v = $("verdict"), errs = r.checks.filter(c => c[1] === "err").length, warns = r.checks.filter(c => c[1] === "warn").length;
    v.className = "verdict";
    if (!state.lf.some(Boolean)) {
      v.replaceChildren("Noch nichts gewählt. ",
        el("button", { type: "button", class: "quiet", text: "Beispiel aus dem Leitfaden laden", onclick: () => { Object.assign(state, clone(EXAMPLE)); change(); } }));
    } else if (r.nLF === 3 && !r.step1) {
      v.classList.add("err"); v.textContent = "Diese Leistungsfächer gehen so nicht zusammen.";
    } else if (errs) {
      v.classList.add("err"); v.textContent = errs === 1 ? "Noch 1 Punkt offen – siehe Regelcheck." : `Noch ${errs} Punkte offen – siehe Regelcheck.`;
    } else if (warns) {
      v.classList.add("ok", "warn"); v.replaceChildren("Gültig. ", el("mark", { text: `${warns} Hinweis${warns > 1 ? "e" : ""}` }), " bitte mit der Oberstufenberatung klären.");
    } else { v.classList.add("ok"); v.textContent = "Deine Wahl erfüllt alle Regeln des Leitfadens."; }

    const c = $("consequences"); c.replaceChildren();
    const nLF = state.lf.filter(Boolean).length;
    if (nLF > 0 && nLF < 3) {
      c.append(el("li", { text: `Noch ${3 - nLF} Leistungsfach${3 - nLF > 1 ? "fächer" : ""}. In den Listen stehen oben nur Fächer, die zu deiner bisherigen Wahl passen.` }));
    }
    if (r.nLF === 3) {
      if (r.distinctLF < 3) c.append(el("li", { text: "Ein Fach ist doppelt gewählt." }));
      else if (r.core < 2) c.append(el("li", { text: "Mindestens zwei Leistungsfächer müssen aus Deutsch, Mathematik, einer Fremdsprache oder einer Naturwissenschaft sein." }));
      else {
        const forced = [r.fD && "Deutsch", r.fM && "Mathematik"].filter(Boolean);
        c.append(el("li", {}, forced.length ? ["Mündlich musst du ", el("strong", { text: forced.join(" und ") }), " prüfen lassen."]
                                             : "Deutsch und Mathe sind schon Leistungsfächer – mündlich bist du freier."));
        if (r.nOpen > r.freeSlots) c.append(el("li", { text: "Ohne Deutsch und Mathe als Leistungsfach muss das dritte Leistungsfach gesellschaftswissenschaftlich sein – sonst bleibt kein Platz für Aufgabenfeld II." }));
        else {
          if (r.nOpen) c.append(el("li", {}, "Eine mündliche Prüfung muss aus ", el("strong", { text: "Aufgabenfeld II" }), " sein: Geschichte, Gemeinschaftskunde, Geographie, Wirtschaft, Religionslehre oder Ethik."));
          const free = r.freeSlots - r.nOpen;
          c.append(el("li", { text: free === 0 ? "Damit sind beide mündlichen Prüfungen festgelegt." : free === 1 ? "Eine mündliche Prüfung kannst du frei wählen." : "Beide mündlichen Prüfungen kannst du frei wählen." }));
        }
      }
    }
    document.querySelectorAll("#lf-slots .slot").forEach(s => s.classList.toggle("bad", r.nLF === 3 && !r.step1));

    const fs = $("fsnw-status");
    fs.className = "fsnw" + (r.fsnwOK ? "" : " err");
    fs.textContent = r.fsnwOK ? "Fremdsprachen und Naturwissenschaften: erfüllt." : "Bei Fremdsprachen und Naturwissenschaften fehlt noch: " + r.fsnwMissing.join("; ") + ".";

    const nb = $("notices");
    nb.replaceChildren(...notices.map(t => el("li", { text: t })));
    nb.hidden = notices.length === 0;

    const ol = $("checks"); ol.replaceChildren();
    r.checks.forEach(([label, st, detail]) => ol.append(el("li", { class: st },
      el("span", { class: "mark", "aria-hidden": "true", text: st === "ok" ? "✓" : st === "err" ? "✗" : "!" }),
      el("span", { class: "check-label" }, el("span", { class: "sr-only", text: st === "ok" ? "Erfüllt: " : st === "err" ? "Nicht erfüllt: " : "Hinweis: " }), label),
      detail ? el("span", { class: "check-detail", text: detail }) : null)));

    const num = $("numbers"); num.replaceChildren();
    [["Ø Stunden pro Woche", r.fmt(r.avgStd), r.avgStd < 32], ["Kurse in Basisfächern", r.basis, r.basis < 30], ["Pflichtkurse Block I", `${r.anr}/40`, r.anr > 40]]
      .forEach(([k, val, bad]) => num.append(el("div", { class: bad && state.lf.some(Boolean) ? "bad" : "" }, el("dt", { text: k }), el("dd", { text: String(val) }))));

    const tb = $("beleg-body"); tb.replaceChildren();
    const rows = r.rows.filter(x => x.rolle).sort((a, b) => b.J - a.J);
    if (!rows.length) tb.append(el("tr", {}, el("td", { colspan: "5", class: "empty", text: "Noch keine Fächer gewählt." })));
    rows.forEach(x => tb.append(el("tr", { class: x.J ? "lf" : "" },
      el("td", { text: x.f.name }), el("td", { text: x.rolle }),
      el("td", { class: "n", text: x.std ? r.fmt(x.std) : "–" }), el("td", { class: "n", text: x.kurse || "–" }), el("td", { class: "n", text: x.anr || "–" }))));
  }

  // Kombinationen
  let koLimit = 60;
  function renderCombos() {
    const q = $("ko-search").value.trim().toLowerCase(), only = $("ko-only").checked;
    const list = COMBOS.filter(c => (!only || c.t.every(n => state.ang[n])) && (!q || c.t.some(n => n.toLowerCase().includes(q))));
    $("ko-count").textContent = `${list.length} von ${COMBOS.length} Kombinationen`;
    const tb = $("ko-body"); tb.replaceChildren();
    if (!list.length) tb.append(el("tr", {}, el("td", { colspan: "5", class: "empty", text: "Keine Kombination passt. Ändere die Suche oder nimm den Haken bei „Nur Fächer, die meine Schule anbietet“ raus." })));
    list.slice(0, koLimit).forEach(c => tb.append(el("tr", {},
      el("td", { "data-label": "Leistungsfächer" }, c.t.join(", "), c.cond.length ? el("span", { class: "tag", title: c.cond.map(n => BY[n].hint).join(" "), text: "Voraussetzung" }) : null),
      el("td", { "data-label": "Muss mündlich", text: c.forced.join(" und ") || "–" }),
      el("td", { "data-label": "Mündlich zusätzlich", text: c.needII ? "ein Fach aus Aufgabenfeld II" : "–" }),
      el("td", { class: "n", "data-label": "Frei wählbar", text: String(c.free) }),
      el("td", { class: "act" }, el("button", { type: "button", class: "quiet", text: "Übernehmen", "aria-label": `${c.t.join(", ")} übernehmen`,
        onclick: () => { state.lf = [...c.t]; change(); document.getElementById("planen").scrollIntoView(); } })))));
    $("ko-more").hidden = list.length <= koLimit;
  }

  function renderSchool() {
    const wrap = $("schule-groups"); wrap.replaceChildren();
    const groups = [
      ["Sprachen", ["Deutsch", "Fremdsprache", "Spät-FS"]], ["Kunst und Musik", ["Kunst/Musik"]],
      ["Gesellschaft", ["Gesellschaft", "Religion/Ethik"]], ["Mathematik und Naturwissenschaften", ["Mathematik", "Naturwissenschaft", "NwT", "Informatik"]],
      ["Wahlbereich und Sonstiges", ["Wahlbereich", "Sport", "Seminarkurs", "AG"]],
    ];
    groups.forEach(([title, cats]) => {
      const chips = el("div", { class: "chips" });
      F.filter(f => cats.includes(f.cat)).forEach(f => chips.append(el("button", { type: "button", class: "chip", id: "chip-" + f.name.replace(/\W+/g, "-"),
        "aria-pressed": String(!!state.ang[f.name]), text: f.name, onclick: () => { state.ang[f.name] = !state.ang[f.name]; change(true); } })));
      wrap.append(el("div", { class: "school-group" }, el("h3", { text: title }), chips));
    });
  }

  function renderRules() {
    const dl = $("rules"); dl.replaceChildren();
    window.KW_REGELN.forEach(x => dl.append(el("dt", { text: x.thema }), el("dd", {}, x.regel + " ", el("span", { class: "seite", text: `(Leitfaden ${x.seite})` }))));
  }

  // Bei jeder Änderung: bereinigen, alles neu aufbauen, Fokus behalten
  function change(keepNotices) {
    const focusId = document.activeElement && document.activeElement.id;
    const fresh = normalize();
    if (!keepNotices || fresh.length) notices = fresh;
    render();
    const touch = window.matchMedia && window.matchMedia("(pointer: coarse)").matches;
    if (!touch && focusId && $(focusId) && $(focusId).tagName === "SELECT") $(focusId).focus({ preventScroll: true });
  }
  function render() {
    const r = compute(state);
    renderSlots(); renderBasis(r); renderSchool(); renderResult(r); renderCombos(); save();
  }

  // ---------- Start ----------
  load();
  normalize();
  renderRules();
  render();
  $("ko-search").addEventListener("input", () => { koLimit = 60; renderCombos(); });
  $("ko-only").addEventListener("change", () => { koLimit = 60; renderCombos(); });
  $("ko-more").addEventListener("click", () => { koLimit += 120; renderCombos(); });
  $("reset").addEventListener("click", () => { const ang = state.ang; state = EMPTY(); state.ang = ang; notices = []; render(); });
  $("share").addEventListener("click", async () => {
    const { ang, ...pick } = state;
    const url = location.origin + location.pathname + "#w=" + encodeURIComponent(JSON.stringify(pick));
    try { await navigator.clipboard.writeText(url); $("share-msg").textContent = "Link kopiert – wer ihn öffnet, sieht deine Wahl."; }
    catch (e) { $("share-msg").textContent = url; }
  });

  // Hell/Dunkel: ohne eigene Wahl folgt die Seite dem Gerät
  const themeBtn = $("theme-toggle"), mq = window.matchMedia ? window.matchMedia("(prefers-color-scheme: dark)") : null;
  const isDark = () => document.documentElement.dataset.theme ? document.documentElement.dataset.theme === "dark" : !!(mq && mq.matches);
  const syncTheme = () => themeBtn.setAttribute("aria-pressed", String(isDark()));
  themeBtn.addEventListener("click", () => {
    const next = isDark() ? "light" : "dark";
    document.documentElement.dataset.theme = next;
    try { localStorage.setItem("kurswahl-theme", next); } catch (e) { /* kein Speicher */ }
    syncTheme();
  });
  if (mq && mq.addEventListener) mq.addEventListener("change", syncTheme);
  syncTheme();

  // für Tests
  window.KW_compute = compute; window.KW_COMBOS = COMBOS;
  window.KW_test = { get state() { return state; }, set(s) { state = Object.assign(EMPTY(), clone(s), { ang: state.ang }); notices = normalize(); render(); },
    setRaw(s) { state = Object.assign(EMPTY(), clone(s), { ang: state.ang }); },
    lfOptions, mdlOptions, fsnwInfo, wahlOptions, coveredBy, mdlFeasible, examOK, missingCount, MDL_ALL, LF_SUBJ };
})();
