const $ = (id) => document.getElementById(id);
const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids); return e; };
const pct = (x) => `${Math.round(x * 100)}`;
const signed = (x, d = 3) => (x >= 0 ? "+" : "−") + Math.abs(x).toFixed(d);
let schema, domain = "university", current = null, simTimer, simSeq = 0, runSeq = 0;

async function api(path, body) {
  const r = await fetch(path, body ? { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) } : undefined);
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(typeof j.detail === "string" ? j.detail : "The request could not be processed.");
  return j;
}

function control(f, value, name = f.name) {
  let c;
  if (f.type === "number") c = el("input", { type: "number", min: f.min, max: f.max, step: "any", value });
  else {
    c = el("select");
    for (const [v, t] of f.choices || [[0, "No"], [1, "Yes"]]) c.append(el("option", { value: v, textContent: t, selected: Number(v) === Number(value) }));
  }
  c.name = name;
  return c;
}

function buildForm() {
  $("core").replaceChildren(); $("rich").replaceChildren();
  for (const f of schema.fields[domain]) (f.core ? $("core") : $("rich")).append(el("label", {}, f.label, control(f, f.default)));
}

function values() {
  return Object.fromEntries(schema.fields[domain].map((f) => [f.name, $("form").elements[f.name].value]));
}

function showPrediction(p) {
  $("gpa").textContent = p.gpa.toFixed(2);
  $("scale").textContent = `of ${p.scale.toFixed(2)} GPA · percentile ${pct(p.percentile)}`;
  $("risk").textContent = p.at_risk ? "At risk" : "Not at risk";
  $("risk").className = "chip" + (p.at_risk ? " bad" : "");
  $("range").style.left = `${p.low * 100}%`; $("range").style.width = `${(p.high - p.low) * 100}%`;
  $("point").style.left = `${p.percentile * 100}%`;
  $("interval").textContent = `90% range: GPA ${p.gpa_low.toFixed(2)} to ${p.gpa_high.toFixed(2)} (percentile ${pct(p.low)} to ${pct(p.high)}).`;
  const r2 = schema.test[domain].R2, weak = r2 < 0.3;
  $("domainNote").className = weak ? "note warn" : "note";
  $("domainNote").textContent = weak
    ? `Predictions for school students are weak (test R² ${r2.toFixed(2)}). Use them only as a rough guide.`
    : `Test R² for this student type: ${r2.toFixed(2)}. See the model card for limits.`;
}

function showShap(p) {
  const rows = [...p.shap, { label: "All other answers", value: p.other }];
  const max = Math.max(...rows.map((r) => Math.abs(r.value)), 1e-6);
  $("shap").replaceChildren(...rows.map((r) => {
    const w = (Math.abs(r.value) / max) * 50, i = el("i");
    Object.assign(i.style, { width: `${w}%`, left: r.value >= 0 ? "50%" : `${50 - w}%`, background: r.value >= 0 ? "var(--pos)" : "var(--neg)" });
    return el("div", { className: "bar" }, el("span", { textContent: (r.actionable ? "● " : "") + r.label }), el("div", { className: "track" }, i), el("span", { className: "num", textContent: signed(r.value) }));
  }));
}

function showOptions(r) {
  const msg = { unreliable: "Options are not offered for this student type because the model is not reliable enough.",
    none_reachable: "No realistic change moves the prediction by a meaningful amount.",
    none_accepted: "Some changes were found, but none passed the agreement and realism checks." }[r.status];
  if (msg) return $("options").replaceChildren(el("p", { className: "muted", textContent: msg }));
  $("options").replaceChildren(...r.options.map((o) => {
    const ul = el("ul", {}, ...o.actions.map((a) => el("li", { textContent: a })));
    const dl = el("dl");
    for (const [k, v] of [["Predicted percentile", pct(o.predicted)], ["Change (CARE)", signed(o.gain * 100, 0)], ["Change (5 models)", signed(o.gain_models * 100, 0)], ["Agreement", `${o.agreement} of 5`], ["Effort", o.effort.toFixed(2)]])
      dl.append(el("dt", { textContent: k }), el("dd", { textContent: v }));
    const b = el("button", { type: "button", className: "ghost", textContent: "Try in What if" });
    b.onclick = () => { resetSliders(); for (const [k, v] of Object.entries(o.changes)) setSlider(k, v); simulate(); $("sliders").scrollIntoView({ behavior: "smooth", block: "center" }); };
    return el("div", { className: "opt" }, ul, dl, b);
  }));
}

function buildSliders(v) {
  $("sliders").replaceChildren(...schema.fields[domain].filter((f) => f.actionable).map((f) => {
    if (f.type !== "number") { const c = control(f, v[f.name], "sim_" + f.name); c.onchange = simulate; return el("label", {}, f.label, c); }
    const out = el("b", { textContent: " " + Number(v[f.name]) });
    const s = el("input", { type: "range", min: f.min, max: f.max, step: "any", value: v[f.name], name: "sim_" + f.name });
    s.oninput = () => { const t = Math.round(s.value / f.step) * f.step; s.dataset.v = t; out.textContent = " " + +t.toFixed(2); simulate(); };
    s.dataset.v = v[f.name];
    return el("label", {}, f.label, out, s);
  }));
}
const simControls = () => [...$("sliders").querySelectorAll("[name^=sim_]")];
function setSlider(name, v) {
  const c = simControls().find((x) => x.name === "sim_" + name); if (!c) return;
  c.value = v;
  if (c.type === "range") { c.dataset.v = v; c.parentElement.querySelector("b").textContent = " " + v; }
}
function resetSliders() { for (const c of simControls()) setSlider(c.name.slice(4), current.values[c.name.slice(4)]); }

function simulate() {
  clearTimeout(simTimer);
  simTimer = setTimeout(async () => {
    const id = ++simSeq, base = current, v = { ...base.values };
    for (const c of simControls()) v[c.name.slice(4)] = c.type === "range" ? c.dataset.v : c.value;
    try {
      const p = await api("/api/simulate", { domain, values: v });
      if (id !== simSeq || base !== current) return;
      $("sim").textContent = `Predicted percentile ${pct(p.percentile)} (${signed((p.percentile - base.p.percentile) * 100, 0)}), GPA ${p.gpa.toFixed(2)}`;
    } catch (e) { $("sim").textContent = e.message; }
  }, 120);
}

$("form").onsubmit = async (ev) => {
  ev.preventDefault();
  const btn = ev.target.querySelector(".primary"), v = values(), id = ++runSeq, d = domain;
  $("error").textContent = ""; btn.disabled = true; btn.textContent = "Predicting…";
  try {
    const p = await api("/api/predict", { domain: d, values: v });
    if (id !== runSeq) return;
    current = { values: v, p };
    $("empty").hidden = true; $("out").hidden = false;
    showPrediction(p); showShap(p); buildSliders(v); $("sim").textContent = "Move a control to see the prediction change.";
    $("options").replaceChildren(el("p", { className: "muted", textContent: "Looking for options…" }));
    api("/api/recourse", { domain: d, values: v }).then((r) => { if (id === runSeq) showOptions(r); })
      .catch((e) => { if (id === runSeq) $("options").replaceChildren(el("p", { className: "error", textContent: e.message })); });
  } catch (e) { $("error").textContent = e.message; }
  finally { btn.disabled = false; btn.textContent = "Predict"; }
};
$("reset").onclick = () => { resetSliders(); simulate(); };

for (const b of $("domain").children) b.onclick = () => {
  domain = b.dataset.d; runSeq++;
  for (const x of $("domain").children) x.setAttribute("aria-pressed", x === b);
  $("out").hidden = true; $("empty").hidden = false; $("error").textContent = ""; buildForm();
};
for (const b of document.querySelectorAll("nav button")) b.onclick = () => {
  for (const x of document.querySelectorAll("nav button")) x.setAttribute("aria-selected", x === b);
  for (const v of document.querySelectorAll(".view")) v.hidden = v.id !== "view-" + b.dataset.view;
  if (b.dataset.view === "card") loadCard();
};

function table(head, rows, numeric = []) {
  const cls = (i) => (numeric.includes(i) ? "n" : "");
  return el("div", { className: "scroll" }, el("table", {}, el("thead", {}, el("tr", {}, ...head.map((h, i) => el("th", { textContent: h, className: cls(i) })))),
    el("tbody", {}, ...rows.map((r) => el("tr", {}, ...r.map((c, i) => el("td", { textContent: c, className: cls(i) })))))));
}

$("bdomain").onchange = () => { $("tpl").href = "/api/template/" + $("bdomain").value; };
$("file").onchange = async (ev) => {
  const f = ev.target.files[0]; if (!f) return;
  $("berror").textContent = ""; $("bout").replaceChildren(el("p", { className: "muted", textContent: "Processing…" }));
  try {
    const r = await api("/api/batch", { domain: $("bdomain").value, csv_text: await f.text() });
    const risky = r.results.filter((x) => x.at_risk).length;
    $("bout").replaceChildren(el("p", { textContent: `${r.results.length} students predicted, ${risky} at risk.` }),
      table(["Student", "Percentile", "90% range", "GPA", "Status"], r.results.map((x) => [x.student_id, pct(x.percentile), `${pct(x.low)}–${pct(x.high)}`, x.gpa.toFixed(2), x.at_risk ? "At risk" : "Not at risk"]), [1, 2, 3]));
    if (r.errors.length) $("bout").append(el("h3", { textContent: "Rows not processed" }), table(["Row", "Student", "Problem"], r.errors.map((x) => [x.row, x.student_id, x.error])));
  } catch (e) { $("bout").replaceChildren(); $("berror").textContent = e.message; }
  ev.target.value = "";
};

let cardLoaded = false;
async function loadCard() {
  if (cardLoaded) return;
  try {
    const m = await api("/api/model-card"), n = (x) => (x == null ? "–" : Number(x).toFixed(3)), c = $("card");
    const perf = (d) => table(["Model", "MAE", "R²", "At-risk AUC", "F1"], Object.entries(m.test[d]).map(([k, v]) => [k, n(v.MAE), n(v.R2), n(v.AUC), n(v.F1)]), [1, 2, 3, 4]);
    c.replaceChildren(el("h2", { textContent: "Model card" }),
      el("p", { textContent: `Trained and tested on ${m.rows.University} university and ${m.rows.School} school records. Results come from one held-out test set, except the robustness checks, which were run afterwards on all university records.` }),
      el("h3", { textContent: "University test results" }), perf("university"),
      el("h3", { textContent: "School test results" }), perf("school"),
      el("h3", { textContent: "90% range coverage" }), table(["Group", "Students", "Coverage", "Mean width"], m.conformal.map((x) => [x.Domain, x.n, n(x["Mondrian coverage"]), n(x["Mondrian width"])]), [1, 2, 3]),
      el("h3", { textContent: "Groups (university test set)" }), table(["Group", "Students", "MAE", "At-risk recall", "Enough students to interpret"], m.fairness.map((x) => [x.Group, x.n, n(x.MAE), n(x["At-risk recall"]), x.Interpretable ? "Yes" : "No"]), [1, 2, 3]),
      el("h3", { textContent: "Robustness checks (university)" }), table(["Check", "Students", "MAE", "R²"], m.checks.map((x) => [x.Check, x.n, n(x.MAE), n(x.R2)]), [1, 2, 3]),
      el("h3", { textContent: "Limits" }),
      el("ul", {}, ...["For advising support only; not for grading, admission or disciplinary decisions.",
        "CARE is not more accurate than the tuned tree models on the test set.",
        "The university file changes part-way through. A model trained on one part transfers poorly to the other, so scores do not show accuracy on new students.",
        "School predictions are weak.", "Suggested changes are differences in model predictions, not proven effects."].map((t) => el("li", { textContent: t }))));
    cardLoaded = true;
  } catch (e) { $("card").replaceChildren(el("p", { className: "error", textContent: e.message })); }
}

api("/api/schema").then((s) => { schema = s; buildForm(); }).catch((e) => { $("error").textContent = e.message; });
