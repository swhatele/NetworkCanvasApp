"""
Network Canvas (Fresco) -> Polinode converter.

Upload one or more Fresco/Network Canvas export zips (or the CSV files from them).
The app combines every interview into one network and gives you an Excel file
with the two sheets Polinode expects:

  Nodes:  Name, <node attributes...>
  Edges:  Source, Target, <edge attributes...>

Run locally with:  streamlit run netcanvas_app.py
"""

import difflib
import io
import posixpath
import re
import zipfile

import pandas as pd
import streamlit as st

# --------------------------------------------------------------------------
# Settings you might want to tweak
# --------------------------------------------------------------------------

# Ego (respondent) columns NOT copied into Polinode: technical fields and
# contact details (Polinode networks are often shared, so emails stay out).
EGO_COLUMNS_TO_DROP = {
    "networkCanvasEgoUUID",
    "networkCanvasSessionID",
    "networkCanvasProtocolName",
    "sessionStart",
    "sessionFinish",
    "sessionExported",
    "APP_VERSION",
    "COMMIT_HASH",
    "workshop_email",
    "name",
    "organization",
}

# Columns in alter (contact) files that hold the person's name, in order of preference.
NAME_COLUMNS = ["name", "information_nodes", "sharing_nodes"]

# Columns in alter files that are layout coordinates; not useful in Polinode.
POSITION_PATTERN = re.compile(r"_(x|y|screenSpaceX|screenSpaceY)$")

# Text answers -> numbers, so Polinode can size/colour by them.
FREQUENCY_SCORES = {
    "never": 0, "rarely": 1, "few_times_year": 2,
    "monthly": 3, "weekly": 4, "daily": 5,
}
TRUST_SCORES = {
    "not_at_all": 0, "slightly": 1, "moderately": 2, "completely": 3,
}

# Name-similarity cutoff for suggesting that two spellings are the same person.
SIMILARITY_CUTOFF = 0.85


# --------------------------------------------------------------------------
# Reading the uploads
# --------------------------------------------------------------------------

def _is_junk(path: str) -> bool:
    """Hidden files that Macs/Windows add to zips (these caused the original crash)."""
    base = posixpath.basename(path)
    return (
        path.startswith("__MACOSX/")
        or "/__MACOSX/" in path
        or base.startswith("._")
        or base.startswith(".")
        or base in {"Thumbs.db", "desktop.ini"}
    )


def _read_csv(raw: bytes) -> pd.DataFrame:
    """Read a CSV as text, trying common encodings."""
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return pd.read_csv(io.BytesIO(raw), dtype=str, keep_default_na=False, encoding=enc)
        except UnicodeDecodeError:
            continue
    raise ValueError("not a readable text CSV")


def _classify(filename: str):
    """Return ('ego'|'edges'|'nodes', type_name) based on the Network Canvas file name."""
    base = posixpath.basename(filename)
    if base.endswith("_ego.csv"):
        return "ego", None
    m = re.search(r"_edgeList(?:_(.+))?\.csv$", base)
    if m:
        return "edges", m.group(1) or ""
    m = re.search(r"_attributeList_(.+)\.csv$", base)
    if m:
        return "nodes", m.group(1)
    return None, None


def collect_tables(uploads):
    """
    uploads: list of (filename, bytes).
    Returns dict with lists of DataFrames: ego, nodes (with _type), edges (with _type),
    plus a list of messages about skipped files.
    """
    tables = {"ego": [], "nodes": [], "edges": []}
    skipped = []

    def handle(name, raw, depth=0):
        if _is_junk(name):
            return
        if name.lower().endswith(".zip"):
            if depth > 2:
                return
            try:
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir():
                            handle(info.filename, zf.read(info), depth + 1)
            except zipfile.BadZipFile:
                skipped.append(f"`{name}` is not a valid zip file.")
            return
        kind, type_name = _classify(name)
        if kind is None:
            return  # graphml etc. - not needed
        try:
            df = _read_csv(raw)
        except Exception as e:  # noqa: BLE001
            skipped.append(f"Couldn't read `{posixpath.basename(name)}` ({e}); skipped it.")
            return
        if kind != "ego":
            df["_type"] = type_name
        tables[kind].append(df)

    for name, raw in uploads:
        handle(name, raw)
    return tables, skipped


# --------------------------------------------------------------------------
# Building the network
# --------------------------------------------------------------------------

def _clean(s) -> str:
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    return re.sub(r"\s+", " ", str(s)).strip()


def _pretty(value: str) -> str:
    """'few_times_year' -> 'Few times year'"""
    v = _clean(value)
    if not v or " " in v or not re.fullmatch(r"[a-z0-9_]+", v):
        return v
    return v.replace("_", " ").capitalize()


def _truthy(v) -> bool:
    return str(v).strip().lower() in {"true", "1", "yes"}


def build_network(tables):
    """Return (respondents, contact_rows, edge_rows, warnings) before name merging."""
    warnings = []

    ego = pd.concat(tables["ego"], ignore_index=True).fillna("") if tables["ego"] else pd.DataFrame()
    if ego.empty:
        return None, None, None, ["No `_ego.csv` files were found in the upload."]
    ego = ego.drop_duplicates(subset="networkCanvasEgoUUID", keep="last")

    # Respondent (ego) names
    ego_name = {}
    respondents = []
    for _, r in ego.iterrows():
        uid = r["networkCanvasEgoUUID"]
        case_id = _clean(r.get("networkCanvasCaseID", ""))
        name = _clean(r.get("name", "")) or case_id or uid[:8]
        if name in ego_name.values():
            warnings.append(f"Two interviews have the respondent name **{name}**; they will be treated as one person.")
        ego_name[uid] = name
        attrs = {"Name": name, "Type": "Respondent", "Interviewed": "Yes",
                 "Case ID": case_id, "Organization": _clean(r.get("organization", ""))}
        for col in ego.columns:
            if col in EGO_COLUMNS_TO_DROP or col == "networkCanvasCaseID":
                continue
            attrs[col] = _pretty(r[col])
        respondents.append(attrs)

    edges = []
    contacts = []  # dicts: Name, Type
    uuid_to_name = {}

    nodes = pd.concat(tables["nodes"], ignore_index=True).fillna("") if tables["nodes"] else pd.DataFrame()
    for _, r in nodes.iterrows():
        uid = r.get("networkCanvasEgoUUID", "")
        if uid not in ego_name:
            warnings.append("A contact list had no matching ego file; those rows were skipped.")
            continue
        src = ego_name[uid]
        node_type = r["_type"]
        name = next((_clean(r[c]) for c in NAME_COLUMNS if c in r and _clean(r[c])), "")
        if not name:
            continue
        uuid_to_name[r.get("networkCanvasUUID", "")] = name
        contacts.append({"Name": name, "Type": node_type})

        base = {"Source": src, "Target": name, "Interview": ego.loc[ego.networkCanvasEgoUUID == uid, "networkCanvasCaseID"].iloc[0]}

        if node_type.lower() == "person":
            made = False
            if _truthy(r.get("seek_information", "")):
                freq = _clean(r.get("frequency", ""))
                trust = _clean(r.get("trust", ""))
                edges.append({**base, "Relationship": "Gets information from",
                              "Frequency": _pretty(freq), "Frequency score": FREQUENCY_SCORES.get(freq),
                              "Trust": _pretty(trust), "Trust score": TRUST_SCORES.get(trust)})
                for label, val, table in (("frequency", freq, FREQUENCY_SCORES), ("trust", trust, TRUST_SCORES)):
                    if val and val not in table:
                        warnings.append(f"Unknown {label} answer `{val}` - its score was left blank.")
                made = True
            if _truthy(r.get("share_information", "")):
                edges.append({**base, "Relationship": "Would share dashboard with",
                              "Share action": _clean(r.get("action", "")),
                              "action_binary": _clean(r.get("action_binary", ""))})
                made = True
            if not made:
                edges.append({**base, "Relationship": "Named"})
        else:
            # Organizations and any other node type: one tie from the respondent.
            edge = {**base, "Relationship": f"{_pretty(node_type)} tie"}
            for col in r.index:
                if col in {"nodeID", "networkCanvasEgoUUID", "networkCanvasUUID", "_type", "name"} or POSITION_PATTERN.search(col):
                    continue
                if _clean(r[col]):
                    edge[col] = _pretty(r[col])
            edges.append(edge)

    # Ties between contacts (Network Canvas edge lists) - empty in many protocols.
    elist = pd.concat(tables["edges"], ignore_index=True).fillna("") if tables["edges"] else pd.DataFrame()
    for _, r in elist.iterrows():
        s = uuid_to_name.get(r.get("networkCanvasSourceUUID", ""))
        t = uuid_to_name.get(r.get("networkCanvasTargetUUID", ""))
        uid = r.get("networkCanvasEgoUUID", "")
        if s and t:
            edges.append({"Source": s, "Target": t,
                          "Relationship": _pretty(r["_type"]) or "Tie between contacts",
                          "Interview": ego.loc[ego.networkCanvasEgoUUID == uid, "networkCanvasCaseID"].iloc[0] if uid in ego_name else ""})

    return respondents, contacts, edges, sorted(set(warnings))


def suggest_merges(respondents, contacts):
    """Find names that are probably the same person spelled differently."""
    count = {}
    for c in contacts:
        count[c["Name"]] = count.get(c["Name"], 0) + 1
    resp_names = {r["Name"] for r in respondents}
    names = sorted(set(count) | resp_names)

    def norm(n):
        n = re.sub(r"\(.*?\)", "", n)          # drop notes in brackets
        return re.sub(r"[^a-z ]", "", n.lower()).strip()

    def rank(n):  # which spelling to keep
        return (n in resp_names, count.get(n, 0), -len(n))

    pairs = []
    seen = set()
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            na, nb = norm(a), norm(b)
            if not na or not nb:
                continue
            if na == nb or difflib.SequenceMatcher(None, na, nb).ratio() >= SIMILARITY_CUTOFF:
                keep, drop = (a, b) if rank(a) >= rank(b) else (b, a)
                if drop not in seen:
                    seen.add(drop)
                    pairs.append({"Merge": True, "Change this name": drop, "Into": keep})
    return pd.DataFrame(pairs, columns=["Merge", "Change this name", "Into"])


def finalize(respondents, contacts, edges, merges: pd.DataFrame):
    """Apply name merges and produce the Polinode Nodes / Edges tables."""
    rename = {}
    if merges is not None and not merges.empty:
        for _, m in merges.iterrows():
            a, b = _clean(m["Change this name"]), _clean(m["Into"])
            if bool(m["Merge"]) and a and b and a != b:
                rename[a] = b

    def fix(n):
        seen = set()
        while n in rename and n not in seen:
            seen.add(n)
            n = rename[n]
        return n

    edges_df = pd.DataFrame(edges)
    edges_df["Source"] = edges_df["Source"].map(fix)
    edges_df["Target"] = edges_df["Target"].map(fix)
    edges_df = edges_df[edges_df["Source"] != edges_df["Target"]]  # someone naming themself
    edges_df = edges_df.drop_duplicates(subset=["Source", "Target", "Relationship"])

    resp_df = pd.DataFrame(respondents)
    resp_df["Name"] = resp_df["Name"].map(fix)
    resp_df = resp_df.drop_duplicates(subset="Name", keep="last")

    contact_df = pd.DataFrame(contacts) if contacts else pd.DataFrame(columns=["Name", "Type"])
    contact_df["Name"] = contact_df["Name"].map(fix)
    contact_df = contact_df.drop_duplicates(subset="Name")
    contact_df = contact_df[~contact_df["Name"].isin(resp_df["Name"])]
    contact_df["Type"] = contact_df["Type"].map(lambda t: "Contact" if t.lower() == "person" else _pretty(t))
    contact_df["Interviewed"] = "No"

    nodes = pd.concat([resp_df, contact_df], ignore_index=True)

    # Make sure every edge end exists as a node.
    missing = (set(edges_df["Source"]) | set(edges_df["Target"])) - set(nodes["Name"])
    if missing:
        nodes = pd.concat([nodes, pd.DataFrame({"Name": sorted(missing), "Type": "Contact", "Interviewed": "No"})],
                          ignore_index=True)

    # How many respondents named each node.
    named_by = edges_df.groupby("Target")["Source"].nunique()
    nodes["Times named"] = nodes["Name"].map(named_by).fillna(0).astype(int)

    front = ["Name", "Type", "Interviewed", "Case ID", "Organization", "Times named"]
    nodes = nodes[[c for c in front if c in nodes] + [c for c in nodes.columns if c not in front]]
    for col in ("Frequency score", "Trust score"):
        if col in edges_df:
            edges_df[col] = pd.to_numeric(edges_df[col], errors="coerce").astype("Int64")
    # Drop columns nobody answered.
    blank = lambda df: [c for c in df.columns if df[c].isna().all() or (df[c].astype(str).str.strip().isin(["", "nan", "<NA>", "None"])).all()]
    edges_df = edges_df.drop(columns=blank(edges_df))
    nodes = nodes.drop(columns=[c for c in blank(nodes) if c != "Name"])
    front_e = ["Source", "Target", "Relationship", "Interview"]
    edges_df = edges_df[[c for c in front_e if c in edges_df] + [c for c in edges_df.columns if c not in front_e]]
    return nodes.sort_values(["Type", "Name"]).reset_index(drop=True), edges_df.reset_index(drop=True)


def to_polinode_excel(nodes: pd.DataFrame, edges: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        nodes.to_excel(xw, sheet_name="Nodes", index=False)
        edges.to_excel(xw, sheet_name="Edges", index=False)
        for ws in xw.book.worksheets:
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 50)
            ws.freeze_panes = "A2"
    return buf.getvalue()


# --------------------------------------------------------------------------
# The web page
# --------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def _process(uploads):
    tables, skipped = collect_tables(list(uploads))
    respondents, contacts, edges, warnings = build_network(tables)
    return respondents, contacts, edges, skipped + warnings


def main():
    st.set_page_config(page_title="Network Canvas → Polinode", page_icon="🕸️", layout="wide")
    st.title("Network Canvas → Polinode")
    st.write(
        "Upload your Fresco / Network Canvas export zip(s). All interviews are combined into "
        "one network and saved as an Excel file you can import straight into Polinode."
    )

    uploaded = st.file_uploader("Export files (.zip or .csv)", type=["zip", "csv"], accept_multiple_files=True)
    if not uploaded:
        st.info("Upload one or more export zips to start. You can upload several exports at once.")
        return

    uploads = tuple((f.name, f.getvalue()) for f in uploaded)
    with st.spinner("Reading interviews..."):
        respondents, contacts, edges, messages = _process(uploads)

    for msg in messages:
        st.warning(msg)
    if not respondents:
        st.error("No interviews found. Make sure you uploaded the zip that Fresco / Network Canvas exported (CSV option).")
        return

    # Step 1 - names
    st.subheader("1. Check names")
    merges = suggest_merges(respondents, contacts)
    if merges.empty:
        st.write("No similar-looking names found.")
    else:
        st.write(
            "These names look like the same person spelled differently. Ticked rows will be merged. "
            "Untick any that are really different people, or edit the **Into** column to choose the spelling. "
            "You can also add your own rows."
        )
    merges = st.data_editor(
        merges, num_rows="dynamic", width="stretch", hide_index=True,
        column_config={"Merge": st.column_config.CheckboxColumn(default=True)},
        key="merges",
    )

    nodes, edges_df = finalize(respondents, contacts, edges, merges)

    # Step 2 - summary + preview
    st.subheader("2. Preview")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Interviews", len(respondents))
    c2.metric("Nodes", len(nodes))
    c3.metric("Edges", len(edges_df))
    c4.metric("Named by 2+ respondents", int((nodes["Times named"] >= 2).sum()))
    tab_n, tab_e = st.tabs(["Nodes", "Edges"])
    tab_n.dataframe(nodes, width="stretch", hide_index=True)
    tab_e.dataframe(edges_df, width="stretch", hide_index=True)

    # Step 3 - download
    st.subheader("3. Download for Polinode")
    st.download_button(
        "⬇️  Download Polinode Excel file",
        data=to_polinode_excel(nodes, edges_df),
        file_name="polinode_network.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
    st.caption("In Polinode: create a new network → upload Excel → choose this file. "
               "Edges point from the respondent to the person they named.")


if __name__ == "__main__":
    main()
