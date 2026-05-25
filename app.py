#!/usr/bin/env python3
"""
ADFinance Odoo Scope Estimator — Streamlit Web Interface
Run: streamlit run app.py
"""

import json
import re
from pathlib import Path

import streamlit as st

from estimate import (
    read_scope_template,
    apply_mapping,
    write_estimator_excel,
    write_rationale_md,
)

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────

TEMPLATE_PATH = Path("scope-interview-template.xlsx")
OUTPUT_DIR    = Path("outputs")
PROJECTS_DIR  = Path.home() / "project-estimator" / "projects"

MVP_LABELS = {
    0:  "MVP0 – Project Management & Base",
    1:  "MVP1 – Procure to Pay",
    2:  "MVP2 – Manufacturing",
    3:  "MVP3 – Inventory",
    4:  "MVP4 – Marketing & Communications",
    5:  "MVP5 – Lead to Quotation (CRM)",
    6:  "MVP6 – Order to Cash",
    7:  "MVP7 – Project Management (Services)",
    8:  "MVP8 – Finance & Accounting",
    9:  "MVP9 – Human Resources",
    10: "MVP10 – Integrations",
    11: "MVP11 – Go-Live Set Up",
    12: "MVP12 – Custom Flows",
}

COMPLEXITY_OPTIONS = ["Low", "Medium", "High"]
PRIORITY_OPTIONS   = ["Must Have", "Will Have", "OUT"]
COMPLEXITY_MAP     = {"Low": "low", "Medium": "medium", "High": "high"}
PRIORITY_MAP       = {"Must Have": "must_have", "Will Have": "will_have", "OUT": "out"}


# ─────────────────────────────────────────────────────────────────────────────
# TEMPLATE LOADING — cached, runs once per server start
# ─────────────────────────────────────────────────────────────────────────────

@st.cache_resource
def load_template_flows():
    """Read scope-interview-template.xlsx once. Returns {mvp_num: [flow_dicts]}."""
    return read_scope_template(str(TEMPLATE_PATH))


def _disp_complexity(v):
    s = str(v).lower()
    if "high" in s:   return "High"
    if "medium" in s: return "Medium"
    return "Low"


def _disp_priority(v):
    if v == "out":       return "OUT"
    if v == "will_have": return "Will Have"
    return "Must Have"


def template_slots(template_flows, n):
    """Return list of slot dicts for MVP n, ready for the form."""
    return [
        {
            "label":      f["label"],
            "active":     f["active"],
            "complexity": _disp_complexity(f["complexity"]),
            "priority":   _disp_priority(f["priority"]),
            "impl_type":  f.get("impl_type", "standard"),
            "is_custom":  f["label"] == "",  # blank template label = user-typed slot
        }
        for f in template_flows.get(n, [])
    ]


# ─────────────────────────────────────────────────────────────────────────────
# SESSION STATE — initialise all widget keys
# ─────────────────────────────────────────────────────────────────────────────

def init_state(template_flows, overrides=None):
    """
    Populate st.session_state with every widget key.
    overrides: a loaded project dict to restore; None = blank defaults.
    """
    pi = overrides or {}
    st.session_state["pi_client_name"]   = pi.get("client_name", "")
    st.session_state["pi_users"]         = int(pi.get("users", 5))
    st.session_state["pi_pricing_model"] = pi.get("pricing_model", "Hourly")
    st.session_state["pi_hourly_tier"]   = pi.get("hourly_tier", "Standard")
    st.session_state["pi_currency"]      = pi.get("currency", "USD")
    st.session_state["pi_license"]       = pi.get("license_included", "Yes")
    st.session_state["pi_companies"]     = int(pi.get("companies", 1))
    st.session_state["pi_import_files"]  = int(pi.get("import_files", 1))

    saved_mvps = pi.get("mvps", {})

    for n in range(13):
        slots      = template_slots(template_flows, n)
        saved_list = saved_mvps.get(str(n), [])

        for i, slot in enumerate(slots):
            sf = saved_list[i] if i < len(saved_list) else slot
            st.session_state[f"mvp{n}_f{i}_active"]     = bool(sf.get("active", slot["active"]))
            st.session_state[f"mvp{n}_f{i}_complexity"] = sf.get("complexity", slot["complexity"])
            st.session_state[f"mvp{n}_f{i}_priority"]   = sf.get("priority",   slot["priority"])
            if slot["is_custom"]:
                st.session_state[f"mvp{n}_f{i}_label"] = sf.get("label", "")

    st.session_state["initialized"]   = True
    st.session_state["last_generated"] = None   # clear any prior download buttons


# ─────────────────────────────────────────────────────────────────────────────
# SNAPSHOT — read all widget values → project dict for JSON + apply_mapping
# ─────────────────────────────────────────────────────────────────────────────

def build_snapshot(template_flows):
    """Read current widget values from session state → serialisable project dict."""
    mvps_out = {}
    for n in range(13):
        slots = template_slots(template_flows, n)
        mvps_out[str(n)] = [
            {
                "label":      st.session_state.get(f"mvp{n}_f{i}_label", slot["label"]) if slot["is_custom"] else slot["label"],
                "active":     st.session_state.get(f"mvp{n}_f{i}_active",     slot["active"]),
                "complexity": st.session_state.get(f"mvp{n}_f{i}_complexity", slot["complexity"]),
                "priority":   st.session_state.get(f"mvp{n}_f{i}_priority",   slot["priority"]),
                "impl_type":  slot["impl_type"],
                "is_custom":  slot["is_custom"],
            }
            for i, slot in enumerate(slots)
        ]
    return {
        "client_name":     st.session_state.get("pi_client_name", ""),
        "users":           st.session_state.get("pi_users", 5),
        "pricing_model":   st.session_state.get("pi_pricing_model", "Hourly"),
        "hourly_tier":     st.session_state.get("pi_hourly_tier", "Standard"),
        "currency":        st.session_state.get("pi_currency", "USD"),
        "license_included":st.session_state.get("pi_license", "Yes"),
        "companies":       st.session_state.get("pi_companies", 1),
        "import_files":    st.session_state.get("pi_import_files", 1),
        "mvps":            mvps_out,
    }


def snapshot_to_mvps(snap):
    """Convert snapshot's mvps dict to the {int: [flow_dicts]} format apply_mapping expects."""
    return {
        int(k): [
            {
                "label":      f["label"],
                "active":     f["active"],
                "complexity": COMPLEXITY_MAP.get(f["complexity"], "low"),
                "impl_type":  f.get("impl_type", "standard"),
                "priority":   PRIORITY_MAP.get(f["priority"], "must_have"),
            }
            for f in flows
        ]
        for k, flows in snap["mvps"].items()
    }


# ─────────────────────────────────────────────────────────────────────────────
# PERSISTENCE — filesystem JSON in ~/project-estimator/projects/
# ─────────────────────────────────────────────────────────────────────────────

def _slug(name):
    return re.sub(r"[^a-zA-Z0-9_-]", "_", name.strip()) or "unnamed"


def save_project(snap):
    if not snap.get("client_name", "").strip():
        return
    PROJECTS_DIR.mkdir(parents=True, exist_ok=True)
    path = PROJECTS_DIR / f"{_slug(snap['client_name'])}.json"
    path.write_text(json.dumps(snap, indent=2), encoding="utf-8")


def list_projects():
    if not PROJECTS_DIR.exists():
        return []
    return sorted(p.stem for p in PROJECTS_DIR.glob("*.json"))


def load_project(stem):
    return json.loads((PROJECTS_DIR / f"{stem}.json").read_text(encoding="utf-8"))


# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR — live totals, recalculates on every rerun
# ─────────────────────────────────────────────────────────────────────────────

def render_sidebar(snap):
    """Compute estimate and display live totals. Returns the estimate dict."""
    est = apply_mapping(
        snapshot_to_mvps(snap),
        import_file_count=snap["import_files"],
        companies=snap["companies"],
    )
    mh = est["hours_must_have"]["total"]
    fs = est["hours_full"]["total"]
    cx = est["complexity"].upper()
    ni = len(est["integration_flags"])

    with st.sidebar:
        st.header("Estimate")
        st.metric("Must Have",         f"{mh} hrs")
        st.metric("Full Scope",        f"{fs} hrs")
        st.metric("Complexity",        cx)
        st.metric("Integration items", ni)
        if est["high_items"]:
            st.warning(f"{len(est['high_items'])} high-complexity flow(s) — review before quoting")

    return est


# ─────────────────────────────────────────────────────────────────────────────
# SCOPE FORM — 13 expandable MVPs, one row per flow
# ─────────────────────────────────────────────────────────────────────────────

def _flow_row(n, i, slot):
    """Render one flow row: checkbox + label (or text input) + complexity + priority."""
    c_chk, c_lbl, c_cmp, c_pri = st.columns([1, 5, 2, 2])

    with c_chk:
        st.checkbox("On", key=f"mvp{n}_f{i}_active", label_visibility="collapsed")

    with c_lbl:
        if slot["is_custom"]:
            st.text_input(
                "Label", key=f"mvp{n}_f{i}_label",
                placeholder="Integration / custom flow name",
                label_visibility="collapsed",
            )
        else:
            # dim inactive rows slightly using markdown
            active = st.session_state.get(f"mvp{n}_f{i}_active", slot["active"])
            color  = "#222" if active else "#999"
            st.markdown(
                f'<p style="margin:6px 0;color:{color};font-size:14px">{slot["label"]}</p>',
                unsafe_allow_html=True,
            )

    with c_cmp:
        st.selectbox(
            "Complexity", options=COMPLEXITY_OPTIONS,
            key=f"mvp{n}_f{i}_complexity", label_visibility="collapsed",
        )

    with c_pri:
        st.selectbox(
            "Priority", options=PRIORITY_OPTIONS,
            key=f"mvp{n}_f{i}_priority", label_visibility="collapsed",
        )


def render_scope_form(template_flows):
    st.subheader("Scope")

    # Column header row
    _, h_lbl, h_cmp, h_pri = st.columns([1, 5, 2, 2])
    h_lbl.markdown("**Flow**")
    h_cmp.markdown("**Complexity**")
    h_pri.markdown("**Priority**")

    for n in range(13):
        slots = template_slots(template_flows, n)
        if not slots:
            continue
        with st.expander(MVP_LABELS[n], expanded=(n == 0)):
            for i, slot in enumerate(slots):
                _flow_row(n, i, slot)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    st.set_page_config(page_title="ADFinance Estimator", layout="wide")
    st.title("ADFinance Odoo Scope Estimator")

    template_flows = load_template_flows()

    # ── One-time state init ───────────────────────────────────────────────────
    if not st.session_state.get("initialized"):
        init_state(template_flows)

    # ── Load / New project bar ────────────────────────────────────────────────
    projects = list_projects()
    c1, c2, c3 = st.columns([2, 4, 1])
    c1.markdown("**Load existing project**")
    with c2:
        selected = st.selectbox(
            "Project", ["— new project —"] + projects,
            key="project_selector", label_visibility="collapsed",
        )
    with c3:
        if st.button("New project"):
            init_state(template_flows)
            st.session_state["project_selector"] = "— new project —"
            st.rerun()

    # Load project if user picked one (guard _last_loaded to avoid re-loading every rerun)
    if selected != "— new project —" and selected != st.session_state.get("_last_loaded"):
        init_state(template_flows, overrides=load_project(selected))
        st.session_state["_last_loaded"] = selected
        st.rerun()

    st.divider()

    # ── Project info ──────────────────────────────────────────────────────────
    st.subheader("Project Info")
    col_a, col_b, col_c = st.columns(3)

    with col_a:
        st.text_input("Client name", key="pi_client_name")
        st.number_input("Number of users", min_value=1, step=1, key="pi_users")

    with col_b:
        st.radio("Pricing model",  ["Hourly", "Per-User Subscription"], key="pi_pricing_model")
        st.radio("Hourly tier",    ["Standard", "Premium"],             key="pi_hourly_tier")

    with col_c:
        st.radio("Currency",          ["USD", "EUR", "RWF"], key="pi_currency")
        st.radio("License included",  ["Yes", "No"],         key="pi_license")

    col_d, col_e, _ = st.columns(3)
    with col_d:
        st.number_input("Number of companies",        min_value=1, step=1, key="pi_companies")
    with col_e:
        st.number_input("Number of data import files", min_value=0, step=1, key="pi_import_files")

    # ── Template picker ───────────────────────────────────────────────────────
    st.subheader("Start from template")
    # Only "Blank" now — extend TEMPLATES dict to add SME / Manufacturing / Hospitality presets
    TEMPLATES = {"Blank": None}
    t_col, b_col = st.columns([4, 1])
    with t_col:
        st.selectbox("Template", list(TEMPLATES.keys()), label_visibility="collapsed")
    with b_col:
        if st.button("Apply template"):
            init_state(template_flows)
            st.rerun()

    st.divider()

    # ── Scope form ────────────────────────────────────────────────────────────
    render_scope_form(template_flows)

    # ── Build snapshot → autosave → live sidebar ──────────────────────────────
    snap = build_snapshot(template_flows)
    save_project(snap)
    est = render_sidebar(snap)

    st.divider()

    # ── Generate button ───────────────────────────────────────────────────────
    st.subheader("Generate Estimate Files")
    if st.button("Generate Estimate Files", type="primary"):
        client = snap["client_name"].strip() or "Project"
        pricing_meta = {
            "model":            snap["pricing_model"],
            "users":            snap["users"],
            "tier":             snap["hourly_tier"].lower(),
            "currency":         snap["currency"],
            "license_included": snap["license_included"],
            "companies":        snap["companies"],
        }
        OUTPUT_DIR.mkdir(exist_ok=True)
        xl_path = write_estimator_excel(est, client, str(OUTPUT_DIR))
        md_path = write_rationale_md(est, pricing_meta, client, str(OUTPUT_DIR))
        st.session_state["last_generated"] = {"xl": xl_path, "md": md_path}

    if st.session_state.get("last_generated"):
        g = st.session_state["last_generated"]
        st.success(f"Files written to {OUTPUT_DIR}/")
        col_xl, col_md = st.columns(2)
        with col_xl:
            with open(g["xl"], "rb") as fh:
                st.download_button(
                    "Download Excel",
                    fh.read(),
                    file_name=Path(g["xl"]).name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_xl",
                )
        with col_md:
            with open(g["md"]) as fh:
                st.download_button(
                    "Download Rationale (MD)",
                    fh.read(),
                    file_name=Path(g["md"]).name,
                    mime="text/markdown",
                    key="dl_md",
                )


if __name__ == "__main__":
    main()
