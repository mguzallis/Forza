#!/usr/bin/env python3
"""Forza SDS Formatter / Rebrander - Streamlit front end.

Run:  streamlit run app.py
"""
import base64
import copy
import io
import os
import re
import tempfile
import zipfile
from datetime import date

import streamlit as st

import sds_draft
from core import (VERTICALS, extract, apply_intake, render, preflight,
                  build_dcn, build_sds_field, DeepLError)

try:
    DEEPL_API_KEY = st.secrets.get("DEEPL_API_KEY", "")
except Exception:
    DEEPL_API_KEY = ""

SHELL_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "shells")
ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
TODAY = date.today().strftime("%m/%d/%Y")
DOCX_MIME = ("application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document")

st.set_page_config(page_title="Forza SDS Formatter",
                   page_icon=os.path.join(ASSETS_DIR, "forza_favicon.png"),
                   layout="centered")

# Forza brand standards (Nov 2025): Regal Blue #1B3764 / Blaze Orange #F16022
# primary, Blue Velvet #09668D / Rusty Nail Orange #D35127 / Slate Grey
# #BFBFBF secondary. Kallisto Heavy is the real brand heading font - embedded
# below as a data URI so it loads with no extra static-file setup; Poppins
# Regular is the documented body font.
with open(os.path.join(ASSETS_DIR, "fonts", "kallisto-heavy.woff2"), "rb") as _fh:
    _KALLISTO_B64 = base64.b64encode(_fh.read()).decode("ascii")

st.markdown(f"""
<style>
@font-face {{
    font-family: 'Kallisto Heavy';
    src: url(data:font/woff2;base64,{_KALLISTO_B64}) format('woff2');
    font-weight: 400 900;
    font-style: normal;
}}
@import url('https://fonts.googleapis.com/css2?family=Poppins:ital,wght@0,400;0,500;0,600;0,700;0,800;1,600&display=swap');

html, body, [class*="css"], .stMarkdown, .stText, p, span, label, div {{
    font-family: 'Poppins', sans-serif;
}}
h1, h2, h3, .stRadio > label {{
    font-family: 'Kallisto Heavy', 'Poppins', sans-serif;
    color: #1B3764;
    letter-spacing: 0.01em;
}}
h1 {{ text-transform: uppercase; }}
.stButton > button[kind="primary"] {{
    font-family: 'Kallisto Heavy', 'Poppins', sans-serif;
    letter-spacing: 0.03em;
    text-transform: uppercase;
}}
.stAlert {{ border-radius: 6px; }}
</style>
""", unsafe_allow_html=True)

with open(os.path.join(ASSETS_DIR, "forza_logo_corporate.png"), "rb") as _fh:
    _LOGO_B64 = base64.b64encode(_fh.read()).decode("ascii")

st.markdown(
    f"""<div style="text-align:center; margin-bottom:22px;">
    <img src="data:image/png;base64,{_LOGO_B64}" width="420"><br>
    <span style="font-family:'Kallisto Heavy','Poppins',sans-serif;
    letter-spacing:0.1em; color:#1B3764; font-size:0.85rem;
    text-transform:uppercase; display:inline-block; margin-top:14px;">
    SDS Formatter &amp; Rebrand Tool</span><br>
    <span style="font-family:'Poppins',sans-serif; color:#666666;
    font-size:0.95rem; display:inline-block; margin-top:6px;">
    Drop in an R&amp;D or Marketing SDS. Get back a branded, correctly
    formatted document.</span>
    </div>""",
    unsafe_allow_html=True)

mode = st.radio(
    "Mode",
    ["Single file", "Rebrand across verticals", "Bulk reformat"],
    horizontal=True,
    help=("Single file: one source, one vertical.\n\n"
          "Rebrand across verticals: one formula, several verticals, each "
          "with its own Trade Name / SDS # / Product Code that you enter - "
          "never auto-derived, since a rebrand is not just a prefix swap.\n\n"
          "Bulk reformat: several different source SDSs, all onto the same "
          "vertical shell."))

LANG_CHOICES = {"English": ("en", "EN"), "French": ("fr", "FR"), "Spanish": ("es", "ES")}
selected_langs = st.multiselect(
    "Languages to generate", list(LANG_CHOICES), default=list(LANG_CHOICES),
    help="Pick only the languages you need. Only English is saved to the "
         "product data table, so nothing is recorded if English is not selected.")
if not selected_langs:
    st.warning("Select at least one language.")
    st.stop()
lang_names = ", ".join(selected_langs)
st.divider()

st.markdown(
    """<div style="font-family:'Kallisto Heavy','Poppins',sans-serif;
    letter-spacing:0.04em; font-size:0.78rem; text-transform:uppercase;
    margin:-10px 0 16px 0; text-align:center;">
    <span style="color:#1B3764;">Purpose-Built </span>
    <span style="color:#BFBFBF;">Performance </span>
    <span style="color:#F16022;">Guaranteed Strength</span>
    </div>""",
    unsafe_allow_html=True)


def intake_fields(key_prefix: str, prefill: dict, section1_caption=True) -> dict:
    """Render the standard 11-field intake form and return the collected dict."""
    c1, c2 = st.columns(2)
    with c1:
        trade_name = st.text_input("Trade Name", prefill.get("trade_name", ""),
                                   key=f"{key_prefix}_tn")
        sds_number = st.text_input("SDS #", prefill.get("sds_number", ""),
                                   help="Format S-XXXX, e.g. S-0196", key=f"{key_prefix}_sds")
        version = st.text_input("Version Number", prefill.get("version", "1"),
                                key=f"{key_prefix}_ver")
    with c2:
        date_of_issue = st.text_input("Date of Issue",
                                      prefill.get("date_of_issue", TODAY),
                                      key=f"{key_prefix}_doi")
        replaces = st.text_input("Replaces (Date / Revision #)", prefill.get("replaces", ""),
                                 help="Freeform - whatever the prior SDS was labeled. "
                                      "E.g. 08/05/2026 / V1, Revision 6, New, or N/A.",
                                 key=f"{key_prefix}_rep")
        effective_date = st.text_input("Effective Date",
                                       prefill.get("effective_date", TODAY),
                                       key=f"{key_prefix}_eff")

    st.markdown("**Section 1**")
    product_name = st.text_input("Product Name", prefill.get("product_name", ""),
                                 key=f"{key_prefix}_pn")
    other_means = st.text_input("Other Means of Identification",
                                prefill.get("other_means", ""), key=f"{key_prefix}_om")
    product_code = st.text_input("Product Code Number", prefill.get("product_code", ""),
                                 key=f"{key_prefix}_pc")
    recommended_use = st.text_input("Recommended Use", prefill.get("recommended_use", ""),
                                    key=f"{key_prefix}_ru")
    recommended_restrictions = st.text_input(
        "Recommended Restrictions", prefill.get("recommended_restrictions", ""),
        key=f"{key_prefix}_rr")
    if section1_caption:
        st.caption("Section 1 always renders in Forza's fixed format. The supplier "
                  "block (company, phone, emergency contact) is constant and is "
                  "never taken from the source document.")

    ver_digits = re.sub(r"\D", "", version) or "1"
    return dict(trade_name=trade_name.strip(), sds_number=sds_number.strip(),
                version=ver_digits, replaces=replaces.strip(),
                date_of_issue=date_of_issue.strip(), effective_date=effective_date.strip(),
                product_name=product_name.strip(), other_means=other_means.strip(),
                product_code=product_code.strip(), recommended_use=recommended_use.strip(),
                recommended_restrictions=recommended_restrictions.strip())


def validate(intake: dict) -> list:
    problems = []
    if not intake["trade_name"]:
        problems.append("Trade Name is required.")
    if not re.match(r"^S-?\d{3,5}$", intake["sds_number"] or ""):
        problems.append("SDS # should look like S-0196.")
    return problems


def sds_number_fields(key_suffix, sds_number, version, trade_name):
    """Three per-language SDS # inputs, each prefilled with the same detected
    SDS #, plus the DCN that would be derived from it. Returns {"EN"/"FR"/
    "ES": sds_number_string}. Each language is a distinct controlled copy -
    French and Spanish will almost always need their own SDS # typed in; the
    footer DCN is derived from whichever SDS # applies, not typed separately.
    """
    st.markdown("**SDS # per language** (each is a separate controlled copy - "
               "the footer DCN is derived from this, and French/Spanish will "
               "almost always need their own)")
    safe_key = re.sub(r"[^0-9A-Za-z_]", "_", f"{key_suffix}_{trade_name}_{sds_number}_{version}")
    cols = st.columns(3)
    out = {}
    for col, label, suffix in zip(cols, ("English", "French", "Spanish"), ("EN", "FR", "ES")):
        val = col.text_input(f"SDS # - {label}", sds_number, key=f"sdsnum_{suffix}_{safe_key}")
        out[suffix] = val
        dcn_preview = (build_dcn(val, version, trade_name) if val and trade_name else "-")
        col.caption(f"DCN: {dcn_preview}")
    return out


def generate_all_languages(sds, intake, shell_path, base_name, sds_number_overrides=None):
    """Render the selected language versions (English, French, Spanish) of one document and
    return {suffix: file_path}. sds_number_overrides is an optional
    {"EN"/"FR"/"ES": sds_number_string} dict - each language version is a
    distinct controlled copy, so French and Spanish will almost always need
    their own SDS # rather than sharing English's; the footer DCN is derived
    from whichever SDS # applies to that language, not typed separately.
    Raises DeepLError (caught by callers) if a DeepL key is configured but
    the API call itself fails, so a bad/expired key surfaces clearly instead
    of silently shipping English-only content labeled as translated.
    """
    sds_number_overrides = sds_number_overrides or {}
    workdir = tempfile.mkdtemp()
    out = {}
    for lang, suffix in (LANG_CHOICES[n] for n in selected_langs):
        lang_intake = dict(intake)
        override = sds_number_overrides.get(suffix)
        if override:
            lang_intake["sds_number"] = override
        fname = f"{base_name}_{suffix}.docx"
        path = os.path.join(workdir, fname)
        render(sds, lang_intake, shell_path, path, lang=lang, deepl_api_key=DEEPL_API_KEY)
        out[suffix] = path
    return out


def show_preflight(sds, intake, key_prefix=""):
    apply_intake(sds, intake)
    report = preflight(sds, intake)
    if not report["warnings"]:
        st.success("No issues found.")
    else:
        for w in report["warnings"]:
            st.warning(w)
        if report["placeholders"]:
            with st.expander(f"Placeholder detail ({len(report['placeholders'])})"):
                for num, title, snippet in report["placeholders"]:
                    st.text(f"Section {num} ({title}): ...{snippet}...")
    return report


def parse_upload(upload):
    raw = upload.read()
    try:
        return extract(raw), None
    except Exception as exc:                                # noqa: BLE001
        return None, str(exc)


# =========================================================== SINGLE FILE ===
if mode == "Single file":
    upload = st.file_uploader("Source SDS (.docx)", type=["docx"])
    if not upload:
        st.info("Upload an SDS to begin.")
        st.stop()

    sds, err = parse_upload(upload)
    if err:
        st.error(f"Could not read that document: {err}")
        st.stop()

    found = sorted(s.number for s in sds.sections)
    if len(found) == 16:
        st.success(f"Parsed all 16 sections, {len(sds.media)} embedded image(s).")
    else:
        missing = [n for n in range(1, 17) if n not in found]
        st.warning(f"Found sections {found}. Missing: {missing or 'none'}.")

    vertical = st.selectbox("Industry", VERTICALS, index=VERTICALS.index("Marine"))
    shell = os.path.join(SHELL_DIR, f"SDS_Shell_{vertical}.docx")

    intake = intake_fields("single", sds.detected)

    st.divider()
    st.metric("SDS # field", build_sds_field(intake["sds_number"], intake["version"])
             if intake["sds_number"] else "-")

    problems = validate(intake)
    for p in problems:
        st.warning(p)

    sds_numbers = sds_number_fields("single", intake["sds_number"], intake["version"],
                                    intake["trade_name"])

    st.subheader("Pre-flight check")
    show_preflight(sds, intake)

    if st.button("Generate SDS", type="primary", disabled=bool(problems)):
        safe = re.sub(r"[^0-9A-Za-z_.-]", "_", intake["trade_name"])
        base = f"Forza_{vertical}_{safe}_SDS_V{intake['version']}"
        try:
            files = generate_all_languages(sds, intake, shell, base,
                                           sds_number_overrides=sds_numbers)
        except DeepLError as e:
            st.error(f"Translation failed: {e}")
        else:
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zip_out:
                for suffix, path in files.items():
                    zip_out.write(path, os.path.basename(path))
            st.download_button("Download all (.zip)", buf.getvalue(),
                               file_name=f"{base}.zip", mime="application/zip")
            st.success(f"Done - {lang_names} version(s) generated. "
                      "Open each in Word and press Ctrl+A then F9 to refresh page totals.")
            if "EN" in files:
                sds_draft.save_and_report(st, sds, intake, vertical=vertical,
                                          file_name=os.path.basename(files["EN"]),
                                          sds_number=sds_numbers.get("EN"))
            if DEEPL_API_KEY:
                st.caption("Hard page breaks are intentionally not carried over. "
                          "French/Spanish content is machine-translated - review before "
                          "distribution.")
            else:
                st.caption("Hard page breaks are intentionally not carried over. No DeepL "
                          "API key is configured, so French/Spanish only have labels and "
                          "verified hazard-code phrases translated; free-text content stays "
                          "in English until a key is added.")

# =============================================== REBRAND ACROSS VERTICALS ===
elif mode == "Rebrand across verticals":
    st.caption("One formula, several verticals. Each vertical keeps the same "
              "hazard data (Sections 2-15) but gets its own identity - type "
              "the real Trade Name, SDS #, and Product Code for each; "
              "nothing here is auto-derived from another vertical's values.")
    upload = st.file_uploader("Source SDS - the base formula (.docx)", type=["docx"],
                              key="A_upload")
    if not upload:
        st.info("Upload the base SDS to rebrand across verticals.")
        st.stop()

    base_sds, err = parse_upload(upload)
    if err:
        st.error(f"Could not read that document: {err}")
        st.stop()

    found = sorted(s.number for s in base_sds.sections)
    st.success(f"Parsed {len(found)}/16 sections, {len(base_sds.media)} embedded image(s).")

    chosen = st.multiselect("Verticals to generate", VERTICALS)
    if not chosen:
        st.info("Pick at least one vertical.")
        st.stop()

    d = base_sds.detected
    shared_defaults = dict(date_of_issue=d.get("date_of_issue", TODAY),
                           effective_date=d.get("effective_date", TODAY),
                           recommended_use=d.get("recommended_use", ""),
                           recommended_restrictions=d.get("recommended_restrictions", ""))

    jobs, problems, sds_num_jobs = {}, {}, {}
    for v in chosen:
        with st.expander(f"{v}", expanded=True):
            intake = intake_fields(f"A_{v}", shared_defaults, section1_caption=False)
            jobs[v] = intake
            p = validate(intake)
            if p:
                problems[v] = p
                for msg in p:
                    st.warning(msg)
            sds_num_jobs[v] = sds_number_fields(f"rebrand_{v}", intake["sds_number"],
                                                intake["version"], intake["trade_name"])

    st.subheader("Pre-flight check")
    for v, intake in jobs.items():
        st.markdown(f"**{v}**")
        show_preflight(copy.deepcopy(base_sds), intake)

    if st.button("Generate all verticals", type="primary", disabled=bool(problems)):
        try:
            names = []
            all_files = {}
            draft_jobs = []
            for v, intake in jobs.items():
                sds_copy = copy.deepcopy(base_sds)
                apply_intake(sds_copy, intake)
                safe = re.sub(r"[^0-9A-Za-z_.-]", "_", intake["trade_name"])
                base_name = f"Forza_{v}_{safe}_SDS_V{intake['version']}"
                files = generate_all_languages(sds_copy, intake,
                                               os.path.join(SHELL_DIR, f"SDS_Shell_{v}.docx"),
                                               base_name, sds_number_overrides=sds_num_jobs[v])
                all_files.update(files)
                names.extend(os.path.basename(p) for p in files.values())
                if "EN" in files:
                    draft_jobs.append((sds_copy, intake, v, files["EN"], sds_num_jobs[v].get("EN")))
        except DeepLError as e:
            st.error(f"Translation failed: {e}")
        else:
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zip_out:
                for path in all_files.values():
                    zip_out.write(path, arcname=os.path.basename(path))
            st.download_button("Download all (.zip)", buf.getvalue(),
                               file_name="Forza_SDS_multivertical.zip", mime="application/zip")
            st.success(f"Generated {len(names)} document(s) - {lang_names} for each vertical: "
                      + ", ".join(names))
            for d_sds, d_intake, d_v, d_en, d_no in draft_jobs:
                sds_draft.save_and_report(st, d_sds, d_intake, vertical=d_v,
                                          file_name=os.path.basename(d_en), sds_number=d_no)

# ============================================================ BULK REFORMAT ===
elif mode == "Bulk reformat":
    st.caption("Several different source SDSs, reformatted onto the same "
              "vertical. Each keeps its own identity - review the prefilled "
              "fields per file before generating.")
    uploads = st.file_uploader("Source SDS files (.docx)", type=["docx"],
                               accept_multiple_files=True, key="B_uploads")
    if not uploads:
        st.info("Upload two or more SDS files to reformat onto one vertical.")
        st.stop()

    vertical = st.selectbox("Industry", VERTICALS, index=VERTICALS.index("Marine"),
                            key="B_vertical")
    shell = os.path.join(SHELL_DIR, f"SDS_Shell_{vertical}.docx")

    parsed, jobs, problems, sds_num_jobs = {}, {}, {}, {}
    for f in uploads:
        s, err = parse_upload(f)
        if err:
            st.error(f"{f.name}: could not read ({err})")
            continue
        parsed[f.name] = s
        found = sorted(x.number for x in s.sections)
        with st.expander(f.name, expanded=False):
            st.caption(f"{len(found)}/16 sections parsed, {len(s.media)} embedded image(s).")
            intake = intake_fields(f"B_{f.name}", s.detected, section1_caption=False)
            jobs[f.name] = intake
            p = validate(intake)
            if p:
                problems[f.name] = p
                for msg in p:
                    st.warning(msg)
            sds_num_jobs[f.name] = sds_number_fields(f"bulk_{f.name}", intake["sds_number"],
                                                     intake["version"], intake["trade_name"])

    st.subheader("Pre-flight check")
    for name, intake in jobs.items():
        st.markdown(f"**{name}**")
        show_preflight(copy.deepcopy(parsed[name]), intake)

    if st.button("Generate all files", type="primary", disabled=bool(problems)):
        try:
            names = []
            all_files = {}
            draft_jobs = []
            for fname_in, intake in jobs.items():
                s = parsed[fname_in]
                apply_intake(s, intake)
                safe = re.sub(r"[^0-9A-Za-z_.-]", "_", intake["trade_name"] or fname_in)
                out_base = f"Forza_{vertical}_{safe}_SDS_V{intake['version']}"
                files = generate_all_languages(s, intake, shell, out_base,
                                               sds_number_overrides=sds_num_jobs[fname_in])
                all_files.update(files)
                names.extend(os.path.basename(p) for p in files.values())
                if "EN" in files:
                    draft_jobs.append((s, intake, files["EN"], sds_num_jobs[fname_in].get("EN")))
        except DeepLError as e:
            st.error(f"Translation failed: {e}")
        else:
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zip_out:
                for path in all_files.values():
                    zip_out.write(path, arcname=os.path.basename(path))
            st.download_button("Download all (.zip)", buf.getvalue(),
                               file_name=f"Forza_{vertical}_batch.zip", mime="application/zip")
            st.success(f"Generated {len(names)} document(s) - {lang_names} for each file: "
                      + ", ".join(names))
            for d_sds, d_intake, d_en, d_no in draft_jobs:
                sds_draft.save_and_report(st, d_sds, d_intake, vertical=vertical,
                                          file_name=os.path.basename(d_en), sds_number=d_no)
