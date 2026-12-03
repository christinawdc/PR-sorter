import io
import re
import hashlib
import zipfile
import time
from urllib.parse import urlparse
from copy import copy

import pandas as pd
import streamlit as st
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz

st.set_page_config(page_title="PR Sorter", page_icon="📊", layout="wide")

# ----------------------------- Detection helpers -----------------------------

def clean_text(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()

def norm(value):
    return re.sub(r"[^a-z0-9]+", "", clean_text(value).lower())

def find_header_row(ws, scan_rows=30):
    """Find the row most likely to contain column headings."""
    best_row, best_score = 1, -1
    for r in range(1, min(ws.max_row, scan_rows) + 1):
        vals = [clean_text(ws.cell(r, c).value).lower() for c in range(1, ws.max_column + 1)]
        nonempty = [v for v in vals if v]
        if not nonempty:
            continue
        score = 0
        for v in nonempty:
            n = norm(v)
            if any(k in n for k in ["manufacturer", "mfr", "brand", "partno", "partnumber",
                                    "serialno", "lineno", "sr", "description", "quantity", "uom"]):
                score += 2
            if len(v) > 100:
                score -= 2
        score += min(len(nonempty), 10) * 0.1
        if score > best_score:
            best_row, best_score = r, score
    return best_row

def detect_columns(headers):
    manufacturer_cols = []
    part_cols = []
    si_candidates = []
    for idx, h in enumerate(headers):
        n = norm(h)
        if not n:
            continue
        if any(k in n for k in ["manufacturer", "manufacturername", "mfr", "brand", "make"]):
            manufacturer_cols.append(idx)
        if ("partno" in n or "partnumber" in n or "mpn" in n):
            part_cols.append(idx)
        if (n in {"si", "sino", "sinumber", "sr", "srno", "serialno", "lineno", "lnno",
                  "itemno", "itemnumber", "line", "linenumber"} or
            any(k in n for k in ["sinumber", "sino", "lineno", "lnno", "srno"])):
            si_candidates.append(idx)
    # A column can sometimes have "Manufacturer 1 / MFR Part No.1" style headers;
    # do not classify part-number headings as manufacturer headings.
    manufacturer_cols = [i for i in manufacturer_cols if i not in part_cols]
    return manufacturer_cols, part_cols, si_candidates

def extract_heading_number(header, kind):
    """Read the numbered slot from headings such as 'Manufacturer 2 (wrap text)'."""
    text = norm(header)
    if kind == "manufacturer":
        match = re.search(r"(?:manufacturer|mfr|brand|make)(\d+)", text)
    else:
        match = re.search(r"(?:partno|partnumber|mpn)(\d+)", text)
    return match.group(1) if match else None

def pair_part_column(manufacturer_idx, manufacturer_cols, manufacturer_header, part_cols, headers):
    """Pair Manufacturer 2 with MFR Part No.2, even if headings contain extra notes."""
    suffix = extract_heading_number(manufacturer_header, "manufacturer")
    if suffix:
        for pidx in part_cols:
            if extract_heading_number(headers[pidx], "part") == suffix:
                return pidx

    # If headings are unnumbered or inconsistent, pair by the order of selected columns.
    ordinal = manufacturer_cols.index(manufacturer_idx)
    if ordinal < len(part_cols):
        return part_cols[ordinal]
    if len(part_cols) == 1:
        return part_cols[0]
    return None

def unique_manufacturers(rows, manufacturer_cols, headers, part_cols):
    names = set()
    for row in rows:
        for mi in manufacturer_cols:
            value = clean_text(row[mi])
            if value:
                names.add(value)
    return sorted(names, key=str.casefold)

def manufacturer_match_score(name, candidate):
    """Score two manufacturer labels using token and character similarity."""
    left = re.sub(r"\b(incorporated|inc|limited|ltd|llc|gmbh|ag|corp|corporation|co|company|spa|srl)\b", " ", clean_text(name).casefold())
    right = re.sub(r"\b(incorporated|inc|limited|ltd|llc|gmbh|ag|corp|corporation|co|company|spa|srl)\b", " ", clean_text(candidate).casefold())
    left = re.sub(r"[^a-z0-9]+", " ", left).strip()
    right = re.sub(r"[^a-z0-9]+", " ", right).strip()
    if not left or not right:
        return 0
    return round(max(fuzz.token_set_ratio(left, right), fuzz.WRatio(left, right)), 1)


def similar_manufacturers(name, candidates, limit=8):
    """Return ranked alternatives; suggestions never change a group by themselves."""
    ranked = [(candidate, manufacturer_match_score(name, candidate))
              for candidate in candidates if candidate != name]
    return sorted(ranked, key=lambda item: (-item[1], item[0].casefold()))[:limit]

# -------------------------- Online manufacturer research --------------------

def search_manufacturer_online(name, max_results=5):
    """Search the public web for a manufacturer. Results are evidence, not identity proof."""
    try:
        from ddgs import DDGS
    except ImportError:
        return {"error": "The ddgs package is not installed. Install it with: python -m pip install ddgs", "results": []}

    query = f'"{name}" manufacturer company official website'
    try:
        with DDGS() as ddgs:
            raw_results = list(ddgs.text(query, max_results=max_results))
        cleaned = []
        for item in raw_results:
            url = clean_text(item.get("href") or item.get("url"))
            domain = urlparse(url).netloc.lower().removeprefix("www.") if url else ""
            cleaned.append({
                "title": clean_text(item.get("title")),
                "url": url,
                "domain": domain,
                "snippet": clean_text(item.get("body") or item.get("snippet")),
            })
        return {"query": query, "results": cleaned}
    except Exception as exc:
        return {"query": query, "error": f"Search failed: {exc}", "results": []}

# ------------------------------- Excel export --------------------------------

def copy_cell(src, dst):
    """Copy a cell safely between workbooks without reusing style-table IDs."""
    dst.value = src.value
    if src.has_style:
        # Copy style components individually so the destination workbook registers
        # them in its own style tables. Copying src._style directly can leave invalid
        # font/fill/border IDs when exporting to a new Workbook().
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.protection = copy(src.protection)
        dst.number_format = src.number_format
    if src.hyperlink:
        dst._hyperlink = copy(src.hyperlink)
    if src.comment:
        dst.comment = copy(src.comment)

def build_output_workbook(source_wb, sheet_name, header_row, headers, output_records,
                          include_all_preamble=True):
    """Create a sorted sheet while copying source cell styles and pre-header rows."""
    src = source_wb[sheet_name]
    out_wb = Workbook()
    dst = out_wb.active
    dst.title = sheet_name[:31]

    # Copy column widths and sheet presentation settings.
    for key, dim in src.column_dimensions.items():
        dst.column_dimensions[key].width = dim.width
        dst.column_dimensions[key].hidden = dim.hidden
    dst.sheet_view.showGridLines = src.sheet_view.showGridLines
    dst.freeze_panes = src.freeze_panes
    dst.sheet_format.defaultRowHeight = src.sheet_format.defaultRowHeight

    # Copy title / preamble rows as-is.
    last_preamble = header_row - 1 if include_all_preamble else 0
    for r in range(1, last_preamble + 1):
        for c in range(1, src.max_column + 1):
            copy_cell(src.cell(r, c), dst.cell(r, c))
        if src.row_dimensions[r].height:
            dst.row_dimensions[r].height = src.row_dimensions[r].height

    # Copy header row and append two transparent audit columns.
    for c in range(1, src.max_column + 1):
        copy_cell(src.cell(header_row, c), dst.cell(header_row, c))
    assigned_col = src.max_column + 1
    assigned_part_col = src.max_column + 2
    dst.cell(header_row, assigned_col).value = "Assigned Manufacturer"
    dst.cell(header_row, assigned_part_col).value = "Assigned Manufacturer Part No."
    for c in [assigned_col, assigned_part_col]:
        # Use the last source header cell as a visual template, copying each style
        # component into the destination workbook's own style tables.
        template = src.cell(header_row, src.max_column)
        target = dst.cell(header_row, c)
        target.font = copy(template.font)
        target.fill = copy(template.fill)
        target.border = copy(template.border)
        target.alignment = copy(template.alignment)
        target.protection = copy(template.protection)
        target.number_format = template.number_format

    # Preserve original rows in sorted order, including duplicates across manufacturers.
    for out_r, rec in enumerate(output_records, start=header_row + 1):
        src_r = rec["source_row"]
        for c in range(1, src.max_column + 1):
            copy_cell(src.cell(src_r, c), dst.cell(out_r, c))
        dst.cell(out_r, assigned_col).value = rec["group"]
        dst.cell(out_r, assigned_part_col).value = rec.get("part_no", "")
        if src.row_dimensions[src_r].height:
            dst.row_dimensions[out_r].height = src.row_dimensions[src_r].height

    # Add filters to the actual header row.
    dst.auto_filter.ref = f"A{header_row}:{get_column_letter(assigned_part_col)}{max(header_row, header_row + len(output_records))}"
    return out_wb

def workbook_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()

# --------------------------------- UI -----------------------------------------

st.title("📊 PR Sorter")
st.caption("Upload a purchase requisition, review manufacturer groups, and export sorted Excel files.")

uploaded = st.file_uploader("Upload PR workbook", type=["xlsx"])
if uploaded is None:
    st.info("Upload an .xlsx or .xlsm workbook to begin.")
    st.markdown("""
    **What this app does**
    - Detects header rows and likely SI / line-number / manufacturer columns.
    - Suggests similar manufacturer names without merging them automatically.
    - Lets you merge names by giving them the same group name.
    - Duplicates a product into each manufacturer group it belongs to.
    - Exports one sorted workbook, separate manufacturer workbooks, or both.
    """)
    st.stop()

try:
    file_bytes = uploaded.getvalue()
    source_wb = load_workbook(io.BytesIO(file_bytes), data_only=False)
except Exception as exc:
    st.error(f"Could not open this workbook: {exc}")
    st.stop()

sheet_name = st.selectbox("Choose worksheet to process", source_wb.sheetnames)
ws = source_wb[sheet_name]
detected_header = find_header_row(ws)
header_row = st.number_input("Header row", min_value=1, max_value=max(1, ws.max_row),
                             value=int(detected_header), step=1)
headers = [clean_text(ws.cell(int(header_row), c).value) or f"Column {c}"
           for c in range(1, ws.max_column + 1)]
manufacturer_guess, part_guess, si_guess = detect_columns(headers)

st.subheader("1. Confirm columns")
col1, col2 = st.columns(2)
with col1:
    manufacturer_cols = st.multiselect(
        "Manufacturer / brand columns (select all that apply)",
        options=list(range(len(headers))),
        default=manufacturer_guess,
        format_func=lambda i: f"{get_column_letter(i+1)} — {headers[i]}"
    )
with col2:
    part_cols = st.multiselect(
        "Manufacturer part-number columns (optional)",
        options=list(range(len(headers))),
        default=part_guess,
        format_func=lambda i: f"{get_column_letter(i+1)} — {headers[i]}"
    )

si_options = [None] + list(range(len(headers)))
si_default = si_guess[0] if si_guess else None
si_col = st.selectbox(
    "SI / line-number column (choose None if this PR has no such column)",
    options=si_options,
    index=si_options.index(si_default),
    format_func=lambda i: "None — preserve original row order" if i is None else f"{get_column_letter(i+1)} — {headers[i]}"
)

if not manufacturer_cols:
    st.warning("Select at least one manufacturer column to continue.")
    st.stop()

# Read worksheet body as raw cell values.
body_start = int(header_row) + 1
raw_rows = []
for r in range(body_start, ws.max_row + 1):
    vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
    if any(v is not None and clean_text(v) for v in vals):
        raw_rows.append({"source_row": r, "values": vals})

if not raw_rows:
    st.warning("No data rows were found below the selected header.")
    st.stop()

# Build unique names and initial suggested groups. Similarity suggestions are only hints.
all_names = sorted({
    clean_text(rec["values"][mi])
    for rec in raw_rows for mi in manufacturer_cols
    if clean_text(rec["values"][mi])
}, key=str.casefold)

# Research state is kept for the current uploaded workbook and worksheet only.
workbook_fingerprint = hashlib.sha256(file_bytes).hexdigest()[:12]
research_key = f"manufacturer_research_{workbook_fingerprint}_{sheet_name}_{int(header_row)}"
if research_key not in st.session_state:
    st.session_state[research_key] = {"results": {}, "next_index": 0}
research_state = st.session_state[research_key]

st.subheader("2. Research manufacturers online")
st.caption(
    "Searches public web results for company names, official websites and business information. "
    "Search results are clues for your review, not proof that two suppliers are the same legal entity."
)
researched_count = len(research_state["results"])
st.write(f"**Researched:** {researched_count:,} / {len(all_names):,} manufacturers")
st.progress(researched_count / max(1, len(all_names)))

research_col1, research_col2 = st.columns([1, 1])
with research_col1:
    batch_size = st.selectbox("Names per search batch", [10, 25, 50], index=1)
    if st.button("🔎 Research next batch", use_container_width=True, disabled=researched_count >= len(all_names)):
        remaining = [name for name in all_names if name not in research_state["results"]]
        batch = remaining[:batch_size]
        progress = st.progress(0.0)
        status = st.empty()
        for index, name in enumerate(batch, start=1):
            status.write(f"Searching {index} of {len(batch)}: **{name}**")
            research_state["results"][name] = search_manufacturer_online(name, max_results=5)
            progress.progress(index / max(1, len(batch)))
            # A small pause reduces the chance of search-provider throttling.
            if index < len(batch):
                time.sleep(0.35)
        research_state["next_index"] = len(research_state["results"])
        st.session_state[research_key] = research_state
        st.rerun()
with research_col2:
    if st.button("↻ Clear research results", use_container_width=True, disabled=researched_count == 0):
        st.session_state[research_key] = {"results": {}, "next_index": 0}
        st.rerun()

if research_state["results"]:
    research_rows = []
    for manufacturer, payload in research_state["results"].items():
        if payload.get("error"):
            research_rows.append({
                "Manufacturer searched": manufacturer,
                "Search result": "Search unavailable",
                "Website": "",
                "What the result says": payload["error"],
                "Source link": "",
            })
        elif not payload.get("results"):
            research_rows.append({
                "Manufacturer searched": manufacturer,
                "Search result": "No results returned",
                "Website": "",
                "What the result says": "Try a different spelling or search manually.",
                "Source link": "",
            })
        else:
            for result in payload["results"]:
                research_rows.append({
                    "Manufacturer searched": manufacturer,
                    "Search result": result["title"],
                    "Website": result["domain"],
                    "What the result says": result["snippet"],
                    "Source link": result["url"],
                })
    research_df = pd.DataFrame(research_rows)
    st.dataframe(
        research_df,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Manufacturer searched": st.column_config.TextColumn(width="medium"),
            "Search result": st.column_config.TextColumn(width="medium"),
            "Website": st.column_config.TextColumn(width="small"),
            "What the result says": st.column_config.TextColumn(width="large"),
            "Source link": st.column_config.LinkColumn("Open source", display_text="Open"),
        },
        height=420,
    )
    # Surface manufacturers that returned the same non-directory website domain.
    # This is only a research lead; it is not treated as proof of common ownership.
    ignored_domains = {
        "linkedin.com", "facebook.com", "instagram.com", "youtube.com", "x.com",
        "wikipedia.org", "bloomberg.com", "zoominfo.com", "dnb.com", "justdial.com",
        "indiamart.com", "tradeindia.com", "alibaba.com", "globalsources.com",
        "yellowpages.com", "mapquest.com", "crunchbase.com",
    }
    domain_to_names = {}
    for manufacturer, payload in research_state["results"].items():
        for result in payload.get("results", []):
            domain = result.get("domain", "")
            if domain and domain not in ignored_domains:
                domain_to_names.setdefault(domain, set()).add(manufacturer)
    shared_domain_rows = []
    for domain, names in sorted(domain_to_names.items()):
        if len(names) > 1:
            ordered_names = sorted(names, key=str.casefold)
            shared_domain_rows.append({
                "Manufacturers with this domain": "  ↔  ".join(ordered_names),
                "Shared website": domain,
                "Interpretation": "Possible common corporate website; verify legal supplier identity",
            })
    if shared_domain_rows:
        st.markdown("**Possible relationships from shared websites**")
        st.dataframe(pd.DataFrame(shared_domain_rows), use_container_width=True, hide_index=True)

    st.caption(
        "Important: search snippets and shared website domains do not establish legal identity. "
        "Check the linked source and supplier/legal-entity name before merging. No names are merged by online research."
    )

st.subheader("3. Review manufacturer names")
st.caption(
    "Review all detected names in one compact table. Use the dropdown in the last column "
    "to merge names; leave the original name selected to keep it separate."
)

with st.expander("＋ Add custom manufacturer names", expanded=False):
    custom_names_text = st.text_area(
        "Add clean manufacturer names (one per line)",
        placeholder="Example:\nFlowserve\nPeroni Pumps\nMy preferred manufacturer name",
        key=f"custom_manufacturers_{uploaded.name}_{sheet_name}",
        help="Every name added here becomes an option in the assignment dropdowns."
    )
custom_names = list(dict.fromkeys(
    clean_text(line) for line in custom_names_text.splitlines() if clean_text(line)
))

# Every detected and custom name is available in each table dropdown.
all_group_options = list(dict.fromkeys(all_names + custom_names))
mapping_rows = []
for name in all_names:
    matches = similar_manufacturers(name, [candidate for candidate in all_group_options if candidate != name], limit=5)
    mapping_rows.append({
        "Detected manufacturer": name,
        "Similar suggestions": "  ·  ".join(
            f"{candidate} ({score:.1f}%)" for candidate, score in matches[:4]
        ) or "—",
        "Assign to manufacturer": name,
    })

mapping_df = pd.DataFrame(mapping_rows)
edited_mapping = st.data_editor(
    mapping_df,
    use_container_width=True,
    hide_index=True,
    height=min(560, max(220, 38 * (len(mapping_df) + 1))),
    column_config={
        "Detected manufacturer": st.column_config.TextColumn(
            "Detected manufacturer", width="large", disabled=True
        ),
        "Similar suggestions": st.column_config.TextColumn(
            "Similar suggestions", width="large", disabled=True,
            help="Up to four closest alternatives with similarity scores. Suggestions do not merge names."
        ),
        "Assign to manufacturer": st.column_config.SelectboxColumn(
            "Assign to manufacturer", width="large", options=all_group_options,
            required=True,
            help="Choose any detected or custom manufacturer name. Leave unchanged to keep separate."
        ),
    },
    key=f"mapping_table_{uploaded.name}_{sheet_name}",
)

name_to_group = {
    clean_text(row["Detected manufacturer"]): (
        clean_text(row["Assign to manufacturer"]) or clean_text(row["Detected manufacturer"])
    )
    for _, row in edited_mapping.iterrows()
}

st.subheader("4. Preview processing")
st.write(f"**Source rows:** {len(raw_rows):,}  |  **Unique manufacturer names:** {len(all_names):,}")
preview_records = []
for rec in raw_rows:
    vals = rec["values"]
    for mi in manufacturer_cols:
        original_name = clean_text(vals[mi])
        if not original_name:
            continue
        group = name_to_group.get(original_name, original_name)
        paired_pi = pair_part_column(mi, manufacturer_cols, headers[mi], part_cols, headers)
        part_no = clean_text(vals[paired_pi]) if paired_pi is not None else ""
        # Prevent duplicate copies of the same row within the same approved group.
        key = (rec["source_row"], group.casefold())
        if not any((x["source_row"], x["group"].casefold()) == key for x in preview_records):
            preview_records.append({
                "source_row": rec["source_row"],
                "values": vals,
                "group": group,
                "original_manufacturer": original_name,
                "part_no": part_no,
                "si_value": vals[si_col] if si_col is not None else None
            })

def si_sort_key(value, original_row):
    if value is None or clean_text(value) == "":
        return (1, 0, "", original_row)
    s = clean_text(value)
    # Numeric values and numeric-looking strings sort numerically.
    try:
        return (0, float(s.replace(",", "")), "", original_row)
    except ValueError:
        # Natural-ish alphanumeric ordering: split digit and text runs.
        parts = re.split(r"(\d+(?:\.\d+)?)", s.casefold())
        token_key = tuple((0, float(x)) if re.fullmatch(r"\d+(?:\.\d+)?", x) else (1, x) for x in parts if x)
        return (0, float("inf"), token_key, original_row)

preview_records.sort(key=lambda x: (x["group"].casefold(), si_sort_key(x["si_value"], x["source_row"])))

if preview_records:
    preview_df = pd.DataFrame([{
        "Manufacturer group": x["group"],
        "SI / line number": clean_text(x["si_value"]),
        "Original manufacturer": x["original_manufacturer"],
        "Manufacturer part number": x["part_no"],
        "Source Excel row": x["source_row"]
    } for x in preview_records])
    st.dataframe(preview_df.head(200), use_container_width=True, hide_index=True)
    if len(preview_df) > 200:
        st.caption("Showing first 200 generated rows in the preview. All rows will be exported.")

group_counts = pd.Series([x["group"] for x in preview_records]).value_counts().sort_index()
st.write(f"**Generated manufacturer assignments:** {len(preview_records):,}  |  **Manufacturer groups:** {len(group_counts):,}")
if not preview_records:
    st.warning("No manufacturer assignments found. Check the selected columns.")
    st.stop()

st.subheader("5. Choose output")
output_mode = st.radio(
    "Output format",
    ["Both combined and individual files", "One combined sorted workbook", "Individual manufacturer workbooks"],
    horizontal=True
)
process = st.button("⚙️ Process and prepare downloads", type="primary", use_container_width=True)

if process:
    # Build sorted record list per group.
    records_by_group = {}
    for rec in preview_records:
        records_by_group.setdefault(rec["group"], []).append(rec)

    combined_wb = build_output_workbook(source_wb, sheet_name, int(header_row), headers, preview_records)
    combined_data = workbook_bytes(combined_wb)

    individual_files = {}
    for group, records in records_by_group.items():
        safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", group).strip("._") or "Manufacturer"
        out_wb = build_output_workbook(source_wb, sheet_name, int(header_row), headers, records)
        individual_files[f"{safe_name}.xlsx"] = workbook_bytes(out_wb)

    st.success("Your PR has been processed.")
    summary = pd.DataFrame([
        {"Manufacturer": group, "Product assignments": len(records)}
        for group, records in sorted(records_by_group.items(), key=lambda x: x[0].casefold())
    ])
    st.dataframe(summary, use_container_width=True, hide_index=True)

    if output_mode in ["Both combined and individual files", "One combined sorted workbook"]:
        st.download_button(
            "⬇️ Download combined sorted workbook",
            data=combined_data,
            file_name="PR_Sorted.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    if output_mode in ["Both combined and individual files", "Individual manufacturer workbooks"]:
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for filename, data in individual_files.items():
                zf.writestr(filename, data)
        st.download_button(
            "⬇️ Download individual manufacturer files (ZIP)",
            data=zip_buffer.getvalue(),
            file_name="PR_By_Manufacturer.zip",
            mime="application/zip"
        )

    # Processing audit CSV, useful for checking duplication decisions.
    audit_df = pd.DataFrame([{
        "Source Excel row": x["source_row"],
        "Original manufacturer": x["original_manufacturer"],
        "Approved manufacturer group": x["group"],
        "Manufacturer part number": x["part_no"],
        "SI / line number": clean_text(x["si_value"])
    } for x in preview_records])
    st.download_button(
        "⬇️ Download processing audit (CSV)",
        data=audit_df.to_csv(index=False).encode("utf-8-sig"),
        file_name="PR_Processing_Audit.csv",
        mime="text/csv"
    )
