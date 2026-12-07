/* Kurswahl-Planer Abitur 2028 – gleiche Logik wie die Excel-Tabelle (scripts/build_planer.py) */
(function () {
  "use strict";

  const F = window.KW_FAECHER;
  const BY = Object.fromEntries(F.map(f => [f.name, f]));
  const CORE = new Set(["Deutsch", "Mathematik", "Fremdsprache", "Naturwissenschaft"]);
  const STORE = "kurswahl-2028";

  const EMPTY = () => ({ lf: ["", "", ""], mdl: ["", ""], rel: "", kumu: "", fsnw: ["", ""], wahl: ["", "", "", ""], ang: null });
  const EXAMPLE = { lf: ["Mathematik", "Physik", "Biologie"], mdl: ["Deutsch", "Ethik"], rel: "Ethik", kumu: "Musik",
                    fsnw: ["Englisch", ""], wahl: ["Vertiefungskurs Mathematik", "", "", ""] };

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
      else if (kurse > 0) rolle = `Basisfach, ${f.std}-stündig`;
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
             fsnwOK, fsnwMissing, avgStd, kurse, basis, anr, fmt };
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

  // ---------- Darstellung ----------
  const $ = id => document.getElementById(id);
  const el = (tag, attrs = {}, ...kids) => {
    const n = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (k === "class") n.className = v; else if (k === "text") n.textContent = v;
      else if (k.startsWith("on")) n.addEventListener(k.slice(2), v); else n.setAttribute(k, v);
    }
    kids.flat().forEach(k => k != null && n.append(k));
    return n;
  };
  const optLabel = n => n + (state.ang[n] ? "" : " (nicht angeboten)");

  function buildSelect(id, options, value, placeholder, onChange, groups) {
    const sel = el("select", { id });
    sel.append(el("option", { value: "", text: placeholder }));
    if (groups) {
      for (const [label, list] of groups) {
        const g = el("optgroup", { label });
        list.forEach(n => g.append(el("option", { value: n, text: optLabel(n) })));
        sel.append(g);
      }
    } else options.forEach(n => sel.append(el("option", { value: n, text: optLabel(n) })));
    sel.value = value || "";
    sel.addEventListener("change", e => { onChange(e.target.value); update(); });
    return sel;
  }

  const LISTS = {
    lf: F.filter(f => f.lf !== "nein").map(f => f.name),
    mdlFach: F.filter(f => f.mdl !== "nein" && f.cat !== "BLL").map(f => f.name),
    bll: F.filter(f => f.cat === "BLL").map(f => f.name),
    rel: ["Religionslehre", "Ethik"],
    kumu: ["Bildende Kunst", "Musik"],
    fsnw: F.filter(f => ["Fremdsprache", "Naturwissenschaft", "NwT", "Informatik"].includes(f.cat)).map(f => f.name),
    wahl: F.filter(f => f.cat !== "BLL").map(f => f.name),
  };

  function renderSlots() {
    const lfRow = $("lf-slots"); lfRow.replaceChildren();
    state.lf.forEach((v, i) => {
      const sel = buildSelect(`lf${i}`, LISTS.lf, v, `${i + 1}. Leistungsfach wählen`, x => { state.lf[i] = x; });
      lfRow.append(el("label", { class: "slot", "data-af": afOf(v) },
        el("span", { class: "sr-only", text: `Leistungsfach ${i + 1}` }),
        el("span", { class: "slot-af", text: v ? (afOf(v) === "–" ? "kein Aufgabenfeld" : `Aufgabenfeld ${afOf(v)}`) : "" }), sel));
    });
    const mRow = $("mdl-slots"); mRow.replaceChildren();
    state.mdl.forEach((v, i) => {
      const sel = buildSelect(`mdl${i}`, null, v, `${i + 1}. mündliches Fach`, x => { state.mdl[i] = x; },
        [["Fächer", LISTS.mdlFach], ["Besondere Lernleistung (z. B. Seminarkurs, Jugend forscht)", LISTS.bll]]);
      mRow.append(el("label", { class: "slot", "data-af": afOf(v) },
        el("span", { class: "sr-only", text: `Mündliches Prüfungsfach ${i + 1}` }),
        el("span", { class: "slot-af", text: v ? (afOf(v) === "–" ? "kein Aufgabenfeld" : `Aufgabenfeld ${afOf(v)}`) : "" }), sel));
    });
    document.querySelectorAll(".slot select").forEach(s => s.classList.toggle("empty", !s.value));
  }

  function renderBasis() {
    const g = $("basis-form"); g.replaceChildren();
    const field = (id, label, hint, list, val, set) => {
      const sel = buildSelect(id, list, val, "–", set);
      sel.classList.toggle("filled", !!val);
      g.append(el("div", { class: "form-field" }, el("label", { for: id, text: label }), sel, hint ? el("span", { class: "hint", text: hint }) : null));
    };
    field("rel", "Religionslehre oder Ethik", "Leer lassen, wenn es schon Leistungsfach ist", LISTS.rel, state.rel, x => { state.rel = x; });
    field("kumu", "Bildende Kunst oder Musik", "Leer lassen, wenn es schon Leistungsfach ist", LISTS.kumu, state.kumu, x => { state.kumu = x; });
    state.fsnw.forEach((v, i) => field(`fsnw${i}`, `Fremdsprache oder Naturwissenschaft ${i + 1}`, "Nur, wenn darunter steht, dass etwas fehlt",
      LISTS.fsnw, v, x => { state.fsnw[i] = x; }));
    state.wahl.forEach((v, i) => field(`wahl${i}`, `Weiteres Fach ${i + 1}`, i === 0 ? "Wahlbereich, Seminarkurs, AG oder freiwillige Fächer" : "",
      LISTS.wahl, v, x => { state.wahl[i] = x; }));
  }

  function renderResult(r) {
    // Aufgabenfelder
    document.querySelectorAll(".field").forEach(n => {
      const a = n.dataset.af, on = r.cover[a];
      n.classList.toggle("on", on); n.classList.toggle("off", !on && state.lf.some(Boolean));
    });

    // Urteil
    const v = $("verdict"), errs = r.checks.filter(c => c[1] === "err").length, warns = r.checks.filter(c => c[1] === "warn").length;
    v.className = "verdict";
    if (!state.lf.some(Boolean)) {
      v.replaceChildren("Noch nichts gewählt. ",
        el("button", { type: "button", class: "quiet", text: "Beispiel aus dem Leitfaden laden", onclick: () => { Object.assign(state, JSON.parse(JSON.stringify(EXAMPLE))); render(); } }));
    } else if (r.nLF === 3 && !r.step1) {
      v.classList.add("err"); v.textContent = "Diese Leistungsfächer gehen so nicht zusammen.";
    } else if (errs) {
      v.classList.add("err"); v.textContent = errs === 1 ? "Noch 1 Punkt offen – siehe Regelcheck." : `Noch ${errs} Punkte offen – siehe Regelcheck.`;
    } else if (warns) {
      v.classList.add("ok", "warn"); v.replaceChildren("Gültig. ", el("mark", { text: `${warns} Hinweis${warns > 1 ? "e" : ""}` }), " bitte mit der Oberstufenberatung klären.");
    } else { v.classList.add("ok"); v.textContent = "Deine Wahl erfüllt alle Regeln des Leitfadens."; }

    // Folgen aus den LF
    const c = $("consequences"); c.replaceChildren();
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

    // FS/NW
    const fs = $("fsnw-status");
    fs.className = "fsnw" + (r.fsnwOK ? "" : " err");
    fs.textContent = r.fsnwOK ? "Fremdsprachen und Naturwissenschaften: erfüllt." : "Bei Fremdsprachen und Naturwissenschaften fehlt noch: " + r.fsnwMissing.join("; ") + ".";

    // Regelcheck
    const ol = $("checks"); ol.replaceChildren();
    r.checks.forEach(([label, st, detail]) => ol.append(el("li", { class: st },
      el("span", { class: "mark", "aria-label": st === "ok" ? "erfüllt" : st === "err" ? "nicht erfüllt" : "Hinweis", text: st === "ok" ? "✓" : st === "err" ? "✗" : "!" }),
      el("span", { class: "check-label", text: label }),
      detail ? el("span", { class: "check-detail", text: detail }) : null)));

    // Zahlen
    const num = $("numbers"); num.replaceChildren();
    [["Ø Stunden pro Woche", r.fmt(r.avgStd), r.avgStd < 32], ["Kurse in Basisfächern", r.basis, r.basis < 30], ["Pflichtkurse Block I", `${r.anr}/40`, r.anr > 40]]
      .forEach(([k, val, bad]) => num.append(el("div", { class: bad && state.lf.some(Boolean) ? "bad" : "" }, el("dt", { text: k }), el("dd", { text: String(val) }))));

    // Belegung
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
      el("td", {}, c.t.join(", "), c.cond.length ? el("span", { class: "tag", title: c.cond.map(n => BY[n].hint).join(" "), text: "Voraussetzung" }) : null),
      el("td", { text: c.forced.join(" und ") || "–" }),
      el("td", { text: c.needII ? "ein Fach aus Aufgabenfeld II" : "–" }),
      el("td", { class: "n", text: String(c.free) }),
      el("td", {}, el("button", { type: "button", class: "quiet", text: "Übernehmen", "aria-label": `${c.t.join(", ")} übernehmen`,
        onclick: () => { state.lf = [...c.t]; render(); document.getElementById("planen").scrollIntoView(); } })))));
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
      F.filter(f => cats.includes(f.cat)).forEach(f => chips.append(el("button", { type: "button", class: "chip", "aria-pressed": String(!!state.ang[f.name]),
        text: f.name, onclick: () => { state.ang[f.name] = !state.ang[f.name]; render(); } })));
      wrap.append(el("div", { class: "school-group" }, el("h3", { text: title }), chips));
    });
  }

  function renderRules() {
    const dl = $("rules"); dl.replaceChildren();
    window.KW_REGELN.forEach(x => dl.append(el("dt", { text: x.thema }), el("dd", {}, x.regel + " ", el("span", { class: "seite", text: `(Leitfaden ${x.seite})` }))));
  }

  function update() {
    const r = compute(state);
    document.querySelectorAll(".slot select").forEach(s => s.classList.toggle("empty", !s.value));
    document.querySelectorAll("#lf-slots .slot, #mdl-slots .slot").forEach((s) => {
      const v = s.querySelector("select").value; s.dataset.af = afOf(v);
      s.querySelector(".slot-af").textContent = v ? (afOf(v) === "–" ? "kein Aufgabenfeld" : `Aufgabenfeld ${afOf(v)}`) : "";
    });
    document.querySelectorAll(".form-field select").forEach(s => s.classList.toggle("filled", !!s.value));
    renderResult(r); renderCombos(); save();
  }
  function render() { renderSlots(); renderBasis(); renderSchool(); update(); }

  // ---------- Start ----------
  load();
  renderRules();
  render();
  $("ko-search").addEventListener("input", () => { koLimit = 60; renderCombos(); });
  $("ko-only").addEventListener("change", () => { koLimit = 60; renderCombos(); });
  $("ko-more").addEventListener("click", () => { koLimit += 120; renderCombos(); });
  $("reset").addEventListener("click", () => { const ang = state.ang; state = EMPTY(); state.ang = ang; render(); });
  $("share").addEventListener("click", async () => {
    const { ang, ...pick } = state;
    const url = location.origin + location.pathname + "#w=" + encodeURIComponent(JSON.stringify(pick));
    try { await navigator.clipboard.writeText(url); $("share-msg").textContent = "Link kopiert – wer ihn öffnet, sieht deine Wahl."; }
    catch (e) { $("share-msg").textContent = url; }
  });

  // für Tests
  window.KW_compute = compute; window.KW_COMBOS = COMBOS;
})();
