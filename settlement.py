# combined_test4_then_test2.py
# Combines:
#   Step 1 = test4.py (Excel1 -> blank PayIn POS + blank PayOut POS for Excel1 negatives)
#   Step 2 = test2.py (Nullify artificial negatives -> month net -> post to Excel4 with sign flip)
#
# Flow:
#   1) User runs Step 1 and downloads 2 files
#   2) User manually clicks "Run Step 2" to proceed

import io
import re
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Combined: test4 -> test2", layout="wide")
st.title("COMBINED APP: Step 1 (test4) → Step 2 (test2)")
st.caption(
    "Step 1 runs first (creates PayIn_UPDATED + PayOut_UPDATED downloads). "
    "Step 2 runs only when you click Run Step 2 (Nullify → Net → Post to Excel4 with sign flip)."
)

# -----------------------------
# Shared Helpers (kept same logic style)
# -----------------------------
def _norm(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(s).strip().lower())

def is_upto(colname: str) -> bool:
    return "upto" in _norm(colname) or "up to" in str(colname).lower()

def is_total(colname: str) -> bool:
    return _norm(colname) == "total" or str(colname).strip().lower() == "total"

def parse_maybe_date(x):
    try:
        ts = pd.to_datetime(x, errors="coerce", dayfirst=True)
        if pd.isna(ts):
            return None
        return ts
    except Exception:
        return None

def parse_dt(x):
    try:
        return pd.to_datetime(x, errors="coerce", dayfirst=True)
    except Exception:
        return pd.NaT

def to_paise(x) -> int:
    try:
        if pd.isna(x):
            return 0
        return int(round(float(str(x).replace(",", "")) * 100))
    except Exception:
        return 0

def from_paise(p: int) -> float:
    return float(p) / 100.0

def pick_col(df: pd.DataFrame, preferred_names, fallback_index: int):
    cols = list(df.columns)
    norm_map = {_norm(c): c for c in cols}
    for name in preferred_names:
        n = _norm(name)
        if n in norm_map:
            return norm_map[n]
        for k, v in norm_map.items():
            if n and n in k:
                return v
    return cols[fallback_index]

def norm_client_code(x) -> str:
    """
    Normalize client code so that:
    - 364110037.0 -> '364110037'
    - ' 364110037 ' -> '364110037'
    - '364110037.00' -> '364110037'
    """
    if pd.isna(x):
        return ""
    s = str(x).strip()
    if re.fullmatch(r"\d+\.0+", s):
        return s.split(".")[0]
    try:
        f = float(s)
        if f.is_integer():
            return str(int(f))
    except Exception:
        pass
    if s.endswith(".0"):
        s = s[:-2]
    return s.strip()

def subset_sum_exact_indices(amounts_paise, target_paise):
    """
    Exact subset sum; earliest rows preferred (do not overwrite dp states).
    Returns list of indices in 'amounts_paise' or None.
    """
    if target_paise < 0:
        return None
    if target_paise == 0:
        return []

    dp = {0: (-1, -1)}  # sum -> (prev_sum, idx_used)
    for i, a in enumerate(amounts_paise):
        if a <= 0 or a > target_paise:
            continue
        for s in sorted(dp.keys(), reverse=True):
            ns = s + a
            if ns > target_paise:
                continue
            if ns in dp:
                continue  # keep earliest found combination
            dp[ns] = (s, i)
            if ns == target_paise:
                # reconstruct
                res = []
                cur = ns
                while cur != 0:
                    prev, idx = dp[cur]
                    res.append(idx)
                    cur = prev
                return list(reversed(res))
    return None

def month_key(ts: pd.Timestamp):
    if pd.isna(ts):
        return None
    return (int(ts.year), int(ts.month))

def is_money_payout_text(s: str) -> bool:
    s = (s or "").lower()
    return ("money" in s) and ("payout" in s)

# session state containers
if "step1_done" not in st.session_state:
    st.session_state.step1_done = False
if "df_payin_updated" not in st.session_state:
    st.session_state.df_payin_updated = None
if "df_payout_updated" not in st.session_state:
    st.session_state.df_payout_updated = None
if "payin_bytes" not in st.session_state:
    st.session_state.payin_bytes = None
if "payout_bytes" not in st.session_state:
    st.session_state.payout_bytes = None


# ============================================================
# STEP 1 (from test4.py) — Excel1 -> blank PayIn + blank PayOut
# ============================================================
st.markdown("---")
st.header("STEP 1 (test4): Excel1 → Blank PayIn POS + Blank PayOut POS-for-NEG")

st.caption(
    "Uploads:\n"
    "• Excel1 (AUM): select up to 3 sheets\n"
    "• PayIn (Excel2)\n"
    "• PayOut (Excel3)\n"
    "Then click RUN Step 1 to download PayIn_UPDATED + PayOut_UPDATED."
)

# -----------------------------
# Part 1: Excel 1 (AUM)
# -----------------------------
st.subheader("1) Upload Excel 1 (AUM) and select up to 3 sheets")

aum_file = st.file_uploader("Upload AUM file", type=["xlsx", "xlsm", "xls"], key="aum_file")
aum_pos_target = {}       # client -> paise
aum_neg_abs_target = {}   # client -> paise (ABS of negative sum)

if aum_file is not None:
    xls = pd.ExcelFile(aum_file)
    selected = st.multiselect("Select up to 3 sheets", xls.sheet_names, default=xls.sheet_names[:1], key="aum_sheets")
    if len(selected) > 3:
        st.error("Select at most 3 sheets.")
        st.stop()

    for sh in selected:
        df = pd.read_excel(xls, sheet_name=sh, header=0)
        if df.shape[1] < 3:
            continue

        client_col = df.columns[0]  # Col A
        df[client_col] = df[client_col].apply(norm_client_code)

        # Detect date columns from headers (skip upto/total)
        date_cols = []
        for c in df.columns[2:]:
            if is_upto(str(c)) or is_total(str(c)):
                continue
            ts = parse_maybe_date(c)
            if ts is not None:
                date_cols.append(c)

        for col in date_cols:
            vals = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
            for code, v in zip(df[client_col].tolist(), vals.tolist()):
                code = norm_client_code(code)
                if not code:
                    continue
                if v > 0:
                    aum_pos_target[code] = aum_pos_target.get(code, 0) + to_paise(v)
                elif v < 0:
                    aum_neg_abs_target[code] = aum_neg_abs_target.get(code, 0) + abs(to_paise(v))

    st.subheader("Targets derived from Excel 1 (AUM)")
    all_clients = sorted(set(aum_pos_target.keys()) | set(aum_neg_abs_target.keys()))
    tdf = pd.DataFrame([
        {
            "Client Code": c,
            "Excel1 POS target": from_paise(aum_pos_target.get(c, 0)),
            "Excel1 NEG abs target": from_paise(aum_neg_abs_target.get(c, 0)),
        }
        for c in all_clients
    ])
    st.dataframe(tdf, use_container_width=True)

# -----------------------------
# Part 2: PayIn upload
# -----------------------------
st.subheader("2) Upload PayIn (Excel 2)")

payin_file = st.file_uploader("Upload PayIn file", type=["xlsx", "xlsm", "xls"], key="payin_file_step1")
df_payin = None
pin_cols = {}

if payin_file is not None:
    df_payin = pd.read_excel(payin_file, sheet_name=0, header=0)

    pin_client = pick_col(df_payin, ["Client Code", "Client Co"], 2)   # Col C
    pin_amt    = pick_col(df_payin, ["Amount", "Amount(in Rs"], 6)     # Col G
    pin_cols = {"client": pin_client, "amt": pin_amt}

    df_payin[pin_client] = df_payin[pin_client].apply(norm_client_code)
    df_payin[pin_amt] = pd.to_numeric(df_payin[pin_amt].astype(str).str.replace(",", ""), errors="coerce")

    st.caption("PayIn preview")
    st.dataframe(df_payin.head(120), use_container_width=True)

# -----------------------------
# Part 3: PayOut upload
# -----------------------------
st.subheader("3) Upload PayOut (Excel 3)")

payout_file = st.file_uploader("Upload PayOut file", type=["xlsx", "xlsm", "xls"], key="payout_file_step1")
df_payout = None
pout_cols = {}

if payout_file is not None:
    df_payout = pd.read_excel(payout_file, sheet_name=0, header=0)

    pout_client = pick_col(df_payout, ["Client Code", "Client Co"], 2)  # Col C
    pout_amt    = pick_col(df_payout, ["Amount", "Amount(in Rs"], 6)    # Col G
    pout_cols = {"client": pout_client, "amt": pout_amt}

    df_payout[pout_client] = df_payout[pout_client].apply(norm_client_code)
    df_payout[pout_amt] = pd.to_numeric(df_payout[pout_amt].astype(str).str.replace(",", ""), errors="coerce")

    st.caption("PayOut preview")
    st.dataframe(df_payout.head(120), use_container_width=True)

# -----------------------------
# Step 1 Run
# -----------------------------
st.subheader("4) RUN Step 1 now (Blanking)")

debug_client_step1 = None
if (df_payin is not None) and (df_payout is not None):
    debug_client_step1 = st.selectbox(
        "Optional debug client (shows details while running)",
        ["(none)"] + sorted(set(df_payin[pin_cols["client"]].dropna().astype(str)) | set(df_payout[pout_cols["client"]].dropna().astype(str))),
        key="dbg_step1"
    )

if st.button("RUN Step 1 (Download 2 files)", key="run_step1"):
    if aum_file is None:
        st.error("Upload Excel1 (AUM) first.")
        st.stop()
    if df_payin is None:
        st.error("Upload PayIn first.")
        st.stop()
    if df_payout is None:
        st.error("Upload PayOut first.")
        st.stop()

    pin_client, pin_amt = pin_cols["client"], pin_cols["amt"]
    pout_client, pout_amt = pout_cols["client"], pout_cols["amt"]

    # --- PayIn: blank subset of POSITIVE rows to match Excel1 POS target
    pin_blank = 0
    pin_no_match = []
    for code, target_p in aum_pos_target.items():
        code = norm_client_code(code)
        if not code or target_p <= 0:
            continue

        sub = df_payin[df_payin[pin_client] == code].copy()
        elig = sub[pd.to_numeric(sub[pin_amt], errors="coerce").fillna(0) > 0]
        if elig.empty:
            pin_no_match.append(code)
            continue

        elig_amounts = [to_paise(x) for x in elig[pin_amt].tolist()]
        idxs = subset_sum_exact_indices(elig_amounts, target_p)
        if idxs is None:
            pin_no_match.append(code)
            continue

        orig_idx = elig.index.tolist()
        to_blank = [orig_idx[i] for i in idxs]
        df_payin.loc[to_blank, pin_amt] = np.nan
        pin_blank += len(to_blank)

        if debug_client_step1 != "(none)" and code == norm_client_code(debug_client_step1):
            st.markdown("### DEBUG PayIn (Step 1)")
            st.write("Client:", code)
            st.write("Target POS:", from_paise(target_p))
            st.write("Blanked rows (amounts):")
            st.dataframe(df_payin.loc[to_blank, [pin_client, pin_amt]])

    # --- PayOut: blank subset of POSITIVE payout rows to match Excel1 NEG-ABS target
    pout_blank = 0
    pout_no_match = []
    for code, target_abs in aum_neg_abs_target.items():
        code = norm_client_code(code)
        if not code or target_abs <= 0:
            continue

        sub = df_payout[df_payout[pout_client] == code].copy()
        elig = sub[pd.to_numeric(sub[pout_amt], errors="coerce").fillna(0) > 0]  # POSITIVES ONLY
        if elig.empty:
            pout_no_match.append(code)
            continue

        elig_amounts = [to_paise(x) for x in elig[pout_amt].tolist()]
        idxs = subset_sum_exact_indices(elig_amounts, target_abs)
        if idxs is None:
            pout_no_match.append(code)
            continue

        orig_idx = elig.index.tolist()
        to_blank = [orig_idx[i] for i in idxs]
        df_payout.loc[to_blank, pout_amt] = np.nan
        pout_blank += len(to_blank)

        if debug_client_step1 != "(none)" and code == norm_client_code(debug_client_step1):
            st.markdown("### DEBUG PayOut (Step 1)")
            st.write("Client:", code)
            st.write("Target NEG abs (match on PayOut positives):", from_paise(target_abs))
            st.write("Blanked payout rows (amounts):")
            st.dataframe(df_payout.loc[to_blank, [pout_client, pout_amt]])

    st.success(
        f"Step 1 done.\n"
        f"PayIn: rows blanked={pin_blank}, clients with no exact match={len(pin_no_match)}\n"
        f"PayOut: rows blanked={pout_blank}, clients with no exact match={len(pout_no_match)}"
    )

    if pin_no_match:
        st.warning("PayIn: exact match not found for (first 30):")
        st.write(pin_no_match[:30])

    if pout_no_match:
        st.warning("PayOut: exact match not found for (first 30):")
        st.write(pout_no_match[:30])

    st.caption("PayIn AFTER blanking (preview)")
    st.dataframe(df_payin.head(200), use_container_width=True)

    st.caption("PayOut AFTER blanking (preview)")
    st.dataframe(df_payout.head(200), use_container_width=True)

    # Create downloads (exact same logic)
    out1 = io.BytesIO()
    with pd.ExcelWriter(out1, engine="openpyxl") as w:
        df_payin.to_excel(w, index=False, sheet_name="PayIn_UPDATED")

    out2 = io.BytesIO()
    with pd.ExcelWriter(out2, engine="openpyxl") as w:
        df_payout.to_excel(w, index=False, sheet_name="PayOut_UPDATED")

    # Store in session_state so Step 2 can reuse without re-upload
    st.session_state.step1_done = True
    st.session_state.df_payin_updated = df_payin.copy()
    st.session_state.df_payout_updated = df_payout.copy()
    st.session_state.payin_bytes = out1.getvalue()
    st.session_state.payout_bytes = out2.getvalue()

    st.download_button(
        "Download PayIn_UPDATED.xlsx",
        data=st.session_state.payin_bytes,
        file_name="PayIn_UPDATED.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_payin_updated"
    )

    st.download_button(
        "Download PayOut_UPDATED.xlsx",
        data=st.session_state.payout_bytes,
        file_name="PayOut_UPDATED.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_payout_updated"
    )

# ============================================================
# STEP 2 (from test2.py) — Nullify -> Net -> Post to Excel4
# ============================================================
st.markdown("---")
st.header("STEP 2 (test2): Run ONLY when you click")
st.caption(
    "This is your original test2 logic:\n"
    "A) Nullify artificial negative PayIn rows using PayOut MONEY PAYOUT rows (subset sum)\n"
    "B) Compute month-wise net after nullification\n"
    "C) Post into Excel4 month columns and multiply posted value by -1\n"
)

step2_enabled = st.checkbox("I want to run Step 2 now", value=False, key="enable_step2")

if step2_enabled:
    st.subheader("Choose inputs for Step 2")
    mode = st.radio(
        "How do you want to provide PayIn + PayOut for Step 2?",
        options=[
            "Use Step 1 outputs (recommended)",
            "Upload PayIn_UPDATED & PayOut_UPDATED manually"
        ],
        index=0,
        key="step2_mode"
    )

    excel4_file = st.file_uploader("Upload Excel4 Quarterly Settlement file", type=["xlsx", "xlsm", "xls"], key="excel4_upload")

    df_payin2 = None
    df_payout2 = None

    if mode == "Use Step 1 outputs (recommended)":
        if not st.session_state.step1_done:
            st.warning("Step 1 not run yet in this session. Run Step 1 first OR switch to manual upload mode.")
        else:
            df_payin2 = st.session_state.df_payin_updated.copy()
            df_payout2 = st.session_state.df_payout_updated.copy()
            st.success("Loaded PayIn + PayOut from Step 1 outputs (in-memory).")

    else:
        payin2_file = st.file_uploader("Upload UPDATED PayIn file (contains _is_artificial if applicable)", type=["xlsx", "xlsm", "xls"], key="payin_step2")
        payout2_file = st.file_uploader("Upload PayOut file", type=["xlsx", "xlsm", "xls"], key="payout_step2")

        if payin2_file is not None:
            df_payin2 = pd.read_excel(payin2_file, sheet_name=0, header=0)
        if payout2_file is not None:
            df_payout2 = pd.read_excel(payout2_file, sheet_name=0, header=0)

    if (df_payin2 is not None) and (df_payout2 is not None) and (excel4_file is not None):

        # -----------------------------
        # Read + Normalize columns (same logic as test2.py)
        # -----------------------------
        payin_client_col = pick_col(df_payin2, ["Client Code", "Client Co"], 2)     # C
        payin_name_col   = pick_col(df_payin2, ["Account Name", "Name"], 3)        # D
        payin_date_col   = pick_col(df_payin2, ["Cheque Date", "Date"], 5)         # F
        payin_amt_col    = pick_col(df_payin2, ["Amount", "Amount(in Rs"], 6)      # G

        if "_is_artificial" not in df_payin2.columns:
            df_payin2["_is_artificial"] = False

        df_payin2[payin_client_col] = df_payin2[payin_client_col].apply(norm_client_code)
        df_payin2[payin_amt_col] = pd.to_numeric(df_payin2[payin_amt_col].astype(str).str.replace(",", ""), errors="coerce").fillna(0.0)
        df_payin2[payin_date_col] = df_payin2[payin_date_col].apply(parse_dt)

        payout_client_col = pick_col(df_payout2, ["Client Code", "Client Co"], 2)   # C
        payout_date_col   = pick_col(df_payout2, ["Cheque Date", "Date"], 5)        # F
        payout_amt_col    = pick_col(df_payout2, ["Amount", "Amount(in Rs"], 6)     # G
        payout_narr_col   = pick_col(df_payout2, ["Narration", "Narr"], 7)          # H

        df_payout2[payout_client_col] = df_payout2[payout_client_col].apply(norm_client_code)
        df_payout2[payout_amt_col] = pd.to_numeric(df_payout2[payout_amt_col].astype(str).str.replace(",", ""), errors="coerce").fillna(0.0)
        df_payout2[payout_date_col] = df_payout2[payout_date_col].apply(parse_dt)
        df_payout2[payout_narr_col] = df_payout2[payout_narr_col].astype(str).fillna("")

        if "_ignored_for_settlement" not in df_payout2.columns:
            df_payout2["_ignored_for_settlement"] = False

        df4 = pd.read_excel(excel4_file, sheet_name=0, header=0)
        excel4_client_col = df4.columns[1]      # Col B
        month_cols = list(df4.columns[3:])      # Col D onwards
        df4[excel4_client_col] = df4[excel4_client_col].apply(norm_client_code)

        # Map (year, month) -> column header in Excel4
        month_map = {}
        for c in month_cols:
            ts = pd.to_datetime(c, errors="coerce", dayfirst=True)
            if pd.notna(ts):
                month_map[(int(ts.year), int(ts.month))] = c

        # -----------------------------
        # Previews
        # -----------------------------
        st.subheader("PayIn preview (Step 2 input)")
        st.dataframe(df_payin2.head(30), use_container_width=True)

        st.subheader("PayOut preview (Step 2 input)")
        st.dataframe(df_payout2.head(30), use_container_width=True)

        # -----------------------------
        # Step A: Nullify
        # -----------------------------
        st.header("Step A — Nullify artificial negatives (PayIn) using PayOut MONEY PAYOUT rows")

        clients = sorted(set(df_payin2[payin_client_col].unique()) | set(df_payout2[payout_client_col].unique()))
        debug_client = st.selectbox("Pick a client to debug (recommended)", ["(none)"] + [c for c in clients if c], key="dbg_step2")

        if st.button("RUN Step 2A (Nullify)", key="run_step2a"):
            nullified = 0
            unmatched = 0
            debug_logs = []

            for client in clients:
                if not client:
                    continue

                # artificial negative targets (each row is its own target)
                art = df_payin2[(df_payin2[payin_client_col] == client) & (df_payin2["_is_artificial"] == True)]
                targets_abs = [abs(to_paise(v)) for v in art[payin_amt_col].tolist() if v < 0]

                if not targets_abs:
                    continue

                # MONEY PAYOUT positive payout rows not ignored
                cand = df_payout2[
                    (df_payout2[payout_client_col] == client)
                    & (df_payout2["_ignored_for_settlement"] == False)
                    & (df_payout2[payout_amt_col] > 0)
                    & (df_payout2[payout_narr_col].apply(is_money_payout_text))
                ]

                if cand.empty:
                    unmatched += len(targets_abs)
                    if debug_client == client:
                        debug_logs.append(f"[{client}] No MONEY PAYOUT candidates found.")
                    continue

                # Keep dynamic pool for this client
                cand_indices = cand.index.tolist()
                cand_amounts = [to_paise(v) for v in cand[payout_amt_col].tolist()]

                # Process targets one by one
                for tgt in targets_abs:
                    idxs = subset_sum_exact_indices(cand_amounts, tgt)
                    if idxs is None:
                        unmatched += 1
                        if debug_client == client:
                            debug_logs.append(
                                f"[{client}] No exact subset match for target {from_paise(tgt)} "
                                f"from candidates sum={from_paise(sum(cand_amounts))}"
                            )
                        continue

                    to_ignore = [cand_indices[i] for i in idxs]
                    df_payout2.loc[to_ignore, "_ignored_for_settlement"] = True
                    nullified += 1

                    if debug_client == client:
                        debug_logs.append(f"[{client}] Target {from_paise(tgt)} matched using payout rows: {to_ignore}")

                    # Remove used indices from pool
                    used = set(idxs)
                    cand_indices = [ix for i, ix in enumerate(cand_indices) if i not in used]
                    cand_amounts = [a for i, a in enumerate(cand_amounts) if i not in used]

            st.success(f"Step 2A done. Matched artificial targets: {nullified} | Unmatched: {unmatched}")

            if debug_client != "(none)":
                st.subheader(f"DEBUG logs for client {debug_client}")
                if debug_logs:
                    st.write("\n".join(debug_logs))
                    st.write("Ignored payout rows (now marked True):")
                    dbg_ignored = df_payout2[(df_payout2[payout_client_col] == debug_client) & (df_payout2["_ignored_for_settlement"] == True)]
                    st.dataframe(dbg_ignored[[payout_date_col, payout_amt_col, payout_narr_col, "_ignored_for_settlement"]], use_container_width=True)
                else:
                    st.write("No logs (client had no artificial targets or already matched).")

        # -----------------------------
        # Step B: Month-wise net (always computed live from current frames)
        # -----------------------------
        st.header("Step B — Month-wise net after nullification")

        df_payin2["_ym"] = df_payin2[payin_date_col].apply(month_key)
        df_payout2["_ym"] = df_payout2[payout_date_col].apply(month_key)

        payout_used = df_payout2[df_payout2["_ignored_for_settlement"] == False].copy()

        pin = df_payin2.copy()
        pout = payout_used.copy()

        pin_pos = pin[pin[payin_amt_col] > 0].groupby([payin_client_col, "_ym"])[payin_amt_col].sum()
        pin_neg = pin[pin[payin_amt_col] < 0].groupby([payin_client_col, "_ym"])[payin_amt_col].sum()

        pout_pos = pout[pout[payout_amt_col] > 0].groupby([payout_client_col, "_ym"])[payout_amt_col].sum()
        pout_neg = pout[pout[payout_amt_col] < 0].groupby([payout_client_col, "_ym"])[payout_amt_col].sum()

        all_keys = sorted(set(pin_pos.index) | set(pin_neg.index) | set(pout_pos.index) | set(pout_neg.index))

        rows = []
        for (client, ym) in all_keys:
            if ym is None:
                continue
            y, m = ym
            p_in_pos = float(pin_pos.get((client, ym), 0.0))
            p_in_neg = float(pin_neg.get((client, ym), 0.0))
            p_out_pos = float(pout_pos.get((client, ym), 0.0))
            p_out_neg = float(pout_neg.get((client, ym), 0.0))

            net_pos = p_in_pos - p_out_pos
            net_neg = p_in_neg + p_out_neg
            net_final = net_pos + net_neg

            rows.append({
                "Client Code": client,
                "Year": y,
                "Month": m,
                "PayIn_Pos": p_in_pos,
                "PayOut_Pos": p_out_pos,
                "Net_Pos (PayIn-PayOut)": net_pos,
                "PayIn_Neg": p_in_neg,
                "PayOut_Neg": p_out_neg,
                "Net_Neg (PayIn+PayOut)": net_neg,
                "Net_Final": net_final,
            })

        net_month_df = pd.DataFrame(rows).sort_values(["Client Code", "Year", "Month"])
        st.dataframe(net_month_df, use_container_width=True)

        # -----------------------------
        # Step C: Post into Excel4 (sign flip)
        # -----------------------------
        st.header("Step C — Post into Excel4 (posted value multiplied by -1)")

        if st.button("POST into Excel4 now (Step 2C)", key="post_step2c"):
            posted = 0
            skipped_zero = 0
            skipped_no_col = 0
            skipped_no_client = 0

            for _, r in net_month_df.iterrows():
                client = norm_client_code(r["Client Code"])
                y = int(r["Year"])
                m = int(r["Month"])
                val = float(r["Net_Final"])

                if abs(val) < 1e-9:
                    skipped_zero += 1
                    continue

                col = month_map.get((y, m))
                if col is None:
                    skipped_no_col += 1
                    continue

                mask = (df4[excel4_client_col] == client)
                if not mask.any():
                    skipped_no_client += 1
                    continue

                # SIGN FLIP (exactly as requested in your test2.py):
                df4.loc[mask, col] = (-1.0) * val
                posted += 1

            st.success(
                f"Posted: {posted} | Zero skipped: {skipped_zero} | No month col: {skipped_no_col} | Client not found: {skipped_no_client}"
            )

            st.subheader("Excel4 Preview")
            st.dataframe(df4.head(60), use_container_width=True)

            out = io.BytesIO()
            with pd.ExcelWriter(out, engine="openpyxl") as w:
                df4.to_excel(w, index=False, sheet_name="Sheet1")

            st.download_button(
                "Download Excel4_UPDATED.xlsx",
                data=out.getvalue(),
                file_name="Excel4_UPDATED.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_excel4_updated"
            )
    else:
        st.info("To run Step 2: provide PayIn + PayOut (via mode above) AND upload Excel4.")
else:
    st.info("Step 2 is OFF. Tick the checkbox above only when you want to run test2 logic.")
