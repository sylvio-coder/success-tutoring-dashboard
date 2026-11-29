"""Admin pages: weekly CRM upload and the master location list."""
from datetime import date, timedelta

import pandas as pd
import streamlit as st

import franchise_inputs as fin
import ingest
import membership_composition as mc
import pnl
import sheet_setup
import sheet_writer as sw

WM_NAME = "Success Tutoring - Business name"
VLOOKUP_TAB = "Vlookup"
EDITABLE = ["Stage", "Status", "GPM", "Country", "Region"]
NUMBER_EDITABLE = ["Royalty Min"]
REVENUE_CALCULATED = [
    "Student Visits", "Revenue per Session", "Revenue per Student",
    "Sessions per Student", "Student per Session", "Sessions per Student Visit",
    "Student Visits per Session",
]
WRITE_HINT = ("If this is a permission error, share the Google Sheet with the "
              "dashboard's service account as an **Editor**.")


def _subtitle(text):
    st.markdown(f'<div class="report-subtitle">{text}</div>', unsafe_allow_html=True)


def _load_master(spreadsheet):
    ws = spreadsheet.worksheet(VLOOKUP_TAB)
    headers, rows = sw.read_tab(ws)
    df = pd.DataFrame([r + [""] * (len(headers) - len(r)) for r in rows], columns=headers)
    df["_row"] = range(2, len(df) + 2)
    df = df[df["Location"].astype(str).str.strip() != ""]
    return ws, headers, df


def _pending():
    return st.session_state.setdefault("pending_new_locations", {})


def _options(df, col, extra=()):
    added = st.session_state.get("extra_options", {}).get(col, set())
    vals = {str(v).strip() for v in df.get(col, pd.Series(dtype=str)).tolist()} | \
        set(extra) | added
    return sorted(v for v in vals if v)


# ── Weekly upload ─────────────────────────────────────────────────────────────
def page_weekly_upload(spreadsheet, df_wm, df_rv, clear_cache):
    st.markdown('<div class="report-title">Weekly Upload</div>', unsafe_allow_html=True)
    _subtitle("Drop in this week's CRM exports as downloaded: Hapana members and "
              "revenue (AU and NZ), in-house members and revenue.")

    files = st.file_uploader("CRM exports", type=["xlsx", "csv"],
                             accept_multiple_files=True, key="upload_files")
    if not files:
        st.info("Upload the weekly export files to see a preview. Nothing is written "
                "to the Sheet until you confirm.")
        return

    exports, file_rows = [], []
    for f in files:
        try:
            e = ingest.read_export(f.name, f.getvalue())
            exports.append(e)
            file_rows.append({"File": f.name, "Detected as": ingest.KIND_LABELS[e["kind"]],
                              "Locations": len(e["rows"]),
                              "Week ending": f"{e['week_end']:%d/%m/%Y}" if e["week_end"] else "?"})
        except ingest.ExportError as err:
            file_rows.append({"File": f.name, "Detected as": "❌ " + str(err),
                              "Locations": 0, "Week ending": ""})
    st.dataframe(pd.DataFrame(file_rows), hide_index=True, use_container_width=True)
    if not exports:
        return

    try:
        _, _, master = _load_master(spreadsheet)
        aliases = sw.read_aliases(spreadsheet)
    except Exception as e:
        st.error(f"Could not read the master location list: {e}")
        return

    res = ingest.combine(exports, master, aliases)

    # Unknown names: map to an existing location, set up as new, or leave out.
    extra_aliases, left_out = {}, set()
    if res["unknown"]:
        st.markdown("#### Locations not in the master list")
        st.caption("Pick the existing location each name refers to (likely matches are "
                   "listed first), or set it up as a new location. A mapping you choose is "
                   "remembered for future uploads.")
        all_names = master["Location"].tolist()
        NEW, SKIP, CHOOSE = "➕ New location (set up on the Locations page)", \
            "Leave out this week", "— choose —"
        for raw, u in sorted(res["unknown"].items()):
            opts = [CHOOSE] + u["suggestions"] + [NEW, SKIP] + \
                [n for n in all_names if n not in u["suggestions"]]
            c1, c2 = st.columns([2, 3])
            c1.markdown(f"**{raw}**  \n<span style='font-size:0.8em'>{', '.join(u['sources'])}"
                        f" · {u['active']:.0f} active</span>", unsafe_allow_html=True)
            choice = c2.selectbox("Maps to", opts, key=f"map_{raw}", label_visibility="collapsed",
                                  format_func=lambda o: f"Existing: {o}" if o in all_names else o)
            if choice == NEW:
                _pending()[raw] = {"week_end": res["week_end"], "sources": u["sources"]}
            else:
                _pending().pop(raw, None)
            if choice == SKIP:
                left_out.add(raw)
            elif choice not in (CHOOSE, NEW):
                extra_aliases[raw] = choice

    # Two rows landing on one site: ask which site the in-house row really is.
    if res["clashes"]:
        st.markdown("#### Same name in both CRMs")
        st.caption("This site appears in both CRMs. If it's moving from Hapana to the in-house "
                   "CRM, choose **Migrating** and the two are added together (remembered until "
                   "you delete its 'Combine CRMs' row in Location Aliases). If they're two "
                   "different sites with the same name, pick the site this row is; that choice "
                   "applies to that CRM only and is remembered.")
        all_names = master["Location"].tolist()
        CHOOSE, NEW = "— choose —", "➕ New location (set up on the Locations page)"
        MIGRATING = "⇄ Migrating: add both CRMs together"
        for c in res["clashes"]:
            scoped = ingest.scoped_alias(c["crm"], c["name"])
            sugg = [n for n in c["suggestions"] if n != c["location"]]
            opts = [CHOOSE, MIGRATING, NEW] + sugg + \
                [n for n in all_names if n not in sugg and n != c["location"]]
            c1, c2 = st.columns([2, 3])
            dash = ""
            if "\u2013" in c["name"] + c["other"]:     # names that differ only by the dash
                dash = (" · this row's name uses a long dash (–)" if "\u2013" in c["name"]
                        else " · this row's name uses a hyphen (-)")
            c1.markdown(f"**{c['crm']}: {c['name']}**  \n<span style='font-size:0.8em'>"
                        f"clashes with {c['other']} ({c['location']}){dash}</span>",
                        unsafe_allow_html=True)
            choice = c2.selectbox("Is", opts, key=f"clash_{scoped}",
                                  label_visibility="collapsed",
                                  format_func=lambda o: f"Existing: {o}" if o in all_names else o)
            if choice == NEW:
                _pending()[scoped] = {"week_end": res["week_end"], "sources": [c["crm"]]}
            else:
                _pending().pop(scoped, None)
                if choice == MIGRATING:
                    extra_aliases[ingest.combine_alias(c["location"])] = c["location"]
                elif choice != CHOOSE:
                    extra_aliases[scoped] = choice

    if extra_aliases:
            res = ingest.combine(exports, master, {**aliases, **extra_aliases})

    unresolved = [n for n in res["unknown"] if n not in left_out]
    for msg in res["errors"]:
        st.error(msg)
    for msg in res["warnings"]:
        st.warning(msg)
    for msg in res["info"]:
        st.info(msg)
    new_clash = [ingest.scoped_alias(c["crm"], c["name"]) for c in res["clashes"]
                 if ingest.scoped_alias(c["crm"], c["name"]) in _pending()]
    if new_clash:
        st.warning("Set up these new locations on the **Locations** page, then come "
                   "back here: " + ", ".join(new_clash))
    if unresolved:
        new = [n for n in unresolved if n in _pending()]
        if new:
            st.warning("Set up these new locations on the **Locations** page, then come "
                       "back here: " + ", ".join(new))
        other = [n for n in unresolved if n not in _pending()]
        if other:
            st.warning("Choose what these names map to: " + ", ".join(other))

    # Week
    default_week = res["week_end"] or (date.today() - timedelta(days=(date.today().weekday() + 1) % 7))
    week_end = st.date_input("Week ending (Sunday)", value=default_week, format="DD/MM/YYYY")
    if week_end.weekday() != 6:
        st.warning("That date isn't a Sunday. The sheet stores each week by its Sunday.")
    wl = ingest.week_label(week_end)
    existing = int((df_wm["Date - Week/Year"].astype(str).str.strip() == wl).sum()) \
        if "Date - Week/Year" in df_wm.columns else 0
    if existing:
        st.info(f"The sheet already has {existing} membership rows for week {wl}. Rows for "
                "the locations in this upload will be replaced, not duplicated.")

    mem, rev = res["membership"], res["revenue"]
    if mem.empty and rev.empty:
        return

    # Rows already in the sheet for this week that this upload won't replace.
    for label, df, new in (("Weekly Membership", df_wm, mem), ("Revenue", df_rv, rev)):
        if df.empty or "Date - Week/Year" not in df.columns or WM_NAME not in df.columns:
            continue
        this_week = df[df["Date - Week/Year"].astype(str).str.strip() == wl][WM_NAME]
        left = sorted(set(this_week) - set(new.get("Location", [])))
        if left:
            st.warning(f"{label} already has week {wl} rows for locations not in this upload, "
                       "which will be kept as they are: " + ", ".join(map(str, left)) +
                       ". If a name is an old spelling of a location in this upload, delete "
                       "that row in the Sheet after confirming.")
    _preview(mem, rev, master, df_wm, df_rv, week_end)

    blocked = bool(res["errors"] or unresolved)
    if st.button(f"✅ Confirm and write week {wl} to the Sheet", type="primary",
                 disabled=blocked):
        try:
            with st.spinner("Writing to the Sheet..."):
                if extra_aliases:
                    sw.add_aliases(spreadsheet, list(extra_aliases.items()))
                m_del, m_add = (0, 0)
                if not mem.empty:
                    m_del, m_add = sw.replace_week(
                        spreadsheet.worksheet("Weekly Membership"),
                        ingest.membership_records(mem, week_end), WM_NAME, wl)
                r_del, r_add = (0, 0)
                if not rev.empty:
                    r_del, r_add = sw.replace_week(
                        spreadsheet.worksheet("Revenue"),
                        ingest.revenue_records(rev, week_end), "Location", wl,
                        prefer_formula=REVENUE_CALCULATED)
            clear_cache()
            st.success(f"Week {wl} written: {m_add} membership rows and {r_add} revenue "
                       f"rows ({m_del + r_del} earlier rows for this week replaced).")
        except Exception as e:
            st.error(f"Writing to the Sheet failed: {e}\n\n{WRITE_HINT}")
    elif blocked:
        st.caption("Resolve the items above to enable writing.")


# ── Monthly P&L upload ────────────────────────────────────────────────────────
def _recent_months(n=24):
    d = date.today().replace(day=1)
    out = []
    for _ in range(n):
        out.append(pnl.period_label(d))
        d = (d - timedelta(days=1)).replace(day=1)
    return out


def page_pnl_upload(spreadsheet, df_wm, df_rv, clear_cache):
    st.markdown('<div class="report-title">P&L Upload</div>', unsafe_allow_html=True)
    _subtitle("Drop in the monthly P&L workbook (e.g. success-insights-pnl-2026-08.xlsx). "
              "Each centre's figures are saved in its own currency to the 'P&L' tab.")

    f = st.file_uploader("P&L workbook", type=["xlsx"], key="pnl_file")
    if not f:
        st.info("Upload the month's P&L workbook to see a preview. Nothing is written to "
                "the Sheet until you confirm.")
        return
    try:
        data = pnl.read_pnl(f.name, f.getvalue())
    except pnl.PnlError as e:
        st.error(str(e))
        return
    try:
        _, _, master = _load_master(spreadsheet)
        aliases = sw.read_aliases(spreadsheet)
    except Exception as e:
        st.error(f"Could not read the master location list: {e}")
        return

    months = _recent_months()
    if data["period"] and data["period"] not in months:
        months.insert(0, data["period"])
    period = st.selectbox("Month", months,
                          index=months.index(data["period"]) if data["period"] else 0,
                          format_func=pnl.period_name, key="pnl_period")
    if not data["period"]:
        st.warning("The month isn't in the file name or title. Check the month above.")
    st.caption(f"Read from the '{data['source']}' tab: {len(data['centres'])} centres declared"
               + (f", {len(data['pending'])} still pending" if data["pending"] else "") + ".")

    centres = pnl.match_centres(data["centres"], master, aliases)

    # Centre names the location list doesn't know: map them or leave them out.
    extra_aliases, left_out = {}, set()
    unknown = centres[centres["Location"].isna()]
    if not unknown.empty:
        st.markdown("#### Centres not in the master list")
        st.caption("Pick the location each name refers to (likely matches first), or leave it "
                   "out. A mapping you choose is remembered for future P&L uploads.")
        all_names = master["Location"].tolist()
        SKIP, CHOOSE = "Leave out this month", "— choose —"
        for _, u in unknown.iterrows():
            opts = [CHOOSE] + u["suggestions"] + [SKIP] + \
                [n for n in all_names if n not in u["suggestions"]]
            c1, c2 = st.columns([2, 3])
            c1.markdown(f"**{u['Centre']}**  \n<span style='font-size:0.8em'>{u['Country']} · "
                        f"revenue {u['Revenue']:,.0f} {u['Currency']}</span>",
                        unsafe_allow_html=True)
            choice = c2.selectbox("Maps to", opts, key=f"pnl_map_{u['Centre']}",
                                  label_visibility="collapsed")
            if choice == SKIP:
                left_out.add(u["Centre"])
            elif choice != CHOOSE:
                extra_aliases[ingest.scoped_alias(pnl.CRM, u["Centre"])] = choice
        if extra_aliases:
            centres = pnl.match_centres(data["centres"], master, {**aliases, **extra_aliases})
    centres.loc[centres["Centre"].isin(left_out), "Location"] = None
    unresolved = [n for n in centres.loc[centres["Location"].isna(), "Centre"]
                  if n not in left_out]

    # The location list's country where the file has none.
    country = dict(zip(master["Location"], master.get("Country", pd.Series(dtype=str))))
    blank = centres["Country"].astype(str).str.strip() == ""
    centres.loc[blank, "Country"] = centres.loc[blank, "Location"].map(country).fillna("")

    clash = centres[centres["Location"].notna()].groupby("Location")["Centre"].apply(list)
    clash = clash[clash.str.len() > 1]
    for loc, names in clash.items():
        st.error(f"{' and '.join(names)} both map to {loc}. Map one of them to another location.")

    st.markdown("#### Preview")
    view = centres.assign(Location=centres["Location"].fillna("(left out)" if left_out else "?"))
    st.dataframe(view[["Centre", "Location", "Country", "Currency", "Status", "Revenue",
                       "Expenses", "EBITDA", "Net Profit"]],
                 hide_index=True, use_container_width=True,
                 column_config={c: st.column_config.NumberColumn(c, format="%,.0f")
                                for c in ["Revenue", "Expenses", "EBITDA", "Net Profit"]})
    st.caption("Own currency. Expenses = cost of sales + operating costs (before interest). "
               "Unrelated Expenses (479) are kept as a memo line and left out of profit.")

    matched = centres[centres["Location"].notna()]
    found = pnl.checks(data["lines"], matched, master)
    with st.expander(f"Data checks ({len(found)})", expanded=bool(len(found))):
        if found.empty:
            st.success("Nothing unusual found.")
        else:
            st.caption("Worth a look before relying on this month. These don't stop the upload.")
            counts = found["Check"].value_counts()
            st.write(" · ".join(f"**{k}**: {v}" for k, v in counts.items()))
            st.dataframe(found, hide_index=True, use_container_width=True)
        trading = master[~master.get("Status", pd.Series("", index=master.index))
                         .astype(str).str.lower().str.contains("closed")]["Location"]
        missing = sorted(set(trading) - set(matched["Location"]))
        if missing:
            st.info(f"{len(missing)} locations in the master list have no P&L for "
                    f"{pnl.period_name(period)}: " + ", ".join(
                        m.removeprefix(ingest.PREFIX) for m in missing))

    existing = set()
    try:
        ws = spreadsheet.worksheet(pnl.PNL_TAB)
        headers, rows = sw.read_tab(ws)
        if "Period" in headers and "Location" in headers:
            pi, li = headers.index("Period"), headers.index("Location")
            existing = {r[li] for r in rows if len(r) > max(pi, li) and r[pi].strip() == period}
    except Exception:
        pass
    if existing:
        st.info(f"The Sheet already has {pnl.period_name(period)} figures for {len(existing)} "
                "locations. Those in this upload will be replaced, not duplicated.")
        kept = sorted(existing - set(matched["Location"]))
        if kept:
            st.warning(f"These locations have earlier {pnl.period_name(period)} figures that "
                       "this upload won't change: " +
                       ", ".join(m.removeprefix(ingest.PREFIX) for m in kept) +
                       ". If they're no longer right (e.g. the centre went back to Pending), "
                       f"delete their {period} rows in the Sheet's '{pnl.PNL_TAB}' tab.")

    if unresolved:
        st.warning("Choose what these names map to: " + ", ".join(unresolved))
    blocked = bool(unresolved) or not clash.empty or matched.empty
    recs = pnl.records(data["lines"], centres, period)
    if st.button(f"✅ Confirm and write {pnl.period_name(period)} to the Sheet",
                 type="primary", disabled=blocked):
        try:
            with st.spinner("Writing to the Sheet..."):
                if extra_aliases:
                    sw.add_aliases(spreadsheet, list(extra_aliases.items()))
                ws = sw.get_or_add_tab(spreadsheet, pnl.PNL_TAB, pnl.PNL_HEADERS)
                deleted, added = sw.replace_week(ws, recs, "Location", period,
                                                 key_header="Period")
                vl_added = sheet_setup.ensure_last_column(
                    spreadsheet.worksheet(VLOOKUP_TAB), "Royalty Min")
            clear_cache()
            st.success(f"{pnl.period_name(period)} written: {added} lines for "
                       f"{matched['Location'].nunique()} locations ({deleted} earlier lines "
                       "for this month replaced).")
            if vl_added:
                st.info("Added a 'Royalty Min' column at the end of the Vlookup tab. Type each "
                        "centre's current minimum royalty there (own currency), or on the "
                        "Locations page. Blank means $2,200.")
        except Exception as e:
            st.error(f"Writing to the Sheet failed: {e}\n\n{WRITE_HINT}")
    elif blocked:
        st.caption("Resolve the items above to enable writing.")


def _preview(mem, rev, master, df_wm, df_rv, week_end):
    country = dict(zip(master["Location"], master["Country"])) if "Country" in master.columns else {}
    st.markdown("#### Preview")

    prev_wm = df_wm[df_wm["Date"].dt.date < week_end]
    prev_date = prev_wm["Date"].max() if not prev_wm.empty else None
    cols = st.columns(2)

    with cols[0]:
        st.markdown("**Membership by country**")
        cur = mem.assign(Country=mem["Location"].map(country)).groupby("Country")[
            ["active", "new", "cancelled"]].sum()
        cur.columns = ["Active", "New", "Cancelled"]
        if prev_date is not None:
            p = df_wm[df_wm["Date"] == prev_date].groupby("Country")["# Active members"].sum()
            cur["Active last week"] = p.reindex(cur.index).fillna(0)
            cur["Change"] = cur["Active"] - cur["Active last week"]
        st.dataframe(cur.astype(int), use_container_width=True)

    with cols[1]:
        st.markdown("**Revenue by country**")
        if not rev.empty:
            cur = rev.assign(Country=rev["Location"].map(country)).groupby("Country")[
                ["gross", "net"]].sum()
            cur.columns = ["Gross", "Net"]
            if prev_date is not None and not df_rv.empty and "Net Revenue" in df_rv.columns:
                p = df_rv[df_rv["Date"] == prev_date].groupby("Country")["Net Revenue"].sum()
                cur["Net last week"] = p.reindex(cur.index).fillna(0)
            st.dataframe(cur.round(0), use_container_width=True)

    # Big week-on-week moves at single locations are worth a second look.
    if prev_date is not None:
        p = df_wm[df_wm["Date"] == prev_date].set_index(WM_NAME)["# Active members"]
        m = mem.set_index("Location")["active"]
        both = pd.DataFrame({"Last week": p.reindex(m.index), "This week": m}).dropna()
        both = both[(both["Last week"] >= 10) &
                    ((both["This week"] - both["Last week"]).abs() / both["Last week"] > 0.3)]
        if not both.empty:
            st.warning("Active members changed by more than 30% at: " +
                       ", ".join(f"{n} ({a:.0f} → {b:.0f})"
                                 for n, (a, b) in both.iterrows()))

    with st.expander(f"Membership rows ({len(mem)})"):
        st.dataframe(mem, hide_index=True, use_container_width=True)
    with st.expander(f"Revenue rows ({len(rev)})"):
        st.dataframe(rev, hide_index=True, use_container_width=True)


# ── Locations (master list) ───────────────────────────────────────────────────
def page_locations(spreadsheet, df_wm, df_rv, clear_cache):
    st.markdown('<div class="report-title">Locations</div>', unsafe_allow_html=True)
    _subtitle("Master location list (Vlookup tab): set GPM, Stage, Status, Country and "
              "Region here. New locations found in uploads appear at the top.")
    try:
        vl_ws, vl_headers, master = _load_master(spreadsheet)
        aliases = sw.read_aliases(spreadsheet)
    except Exception as e:
        st.error(f"Could not read the Vlookup tab: {e}")
        return

    matcher = ingest.LocationMatcher(master["Location"].tolist(), aliases)
    first_week = ingest.first_active_week(df_wm) if not df_wm.empty else {}

    _new_locations(spreadsheet, vl_ws, master, matcher, first_week, df_wm, df_rv, clear_cache)
    _master_editor(vl_ws, vl_headers, master, df_wm, clear_cache)

    with st.expander(f"Name matching list ({len(aliases)})"):
        st.caption("Other spellings used in CRM exports, and the location each one means. "
                   f"Stored in the '{sw.ALIASES_TAB}' tab.")
        if aliases:
            st.dataframe(pd.DataFrame(sorted(aliases.items()), columns=["Name in export", "Location"]),
                         hide_index=True, use_container_width=True)

    _data_checks(spreadsheet, df_wm, df_rv, clear_cache)


def _new_locations(spreadsheet, vl_ws, master, matcher, first_week, df_wm, df_rv, clear_cache):
    pending = _pending()
    # Names already in the sheet data that the master list doesn't know.
    in_data = {}
    for df, col in ((df_wm, WM_NAME), (df_rv, WM_NAME)):
        if df.empty or col not in df.columns:
            continue
        for name, last in df.groupby(col)["Date"].max().items():
            if str(name).strip() and matcher.resolve(name) is None and not ingest.is_excluded(name):
                in_data[name] = max(last, in_data.get(name, last))

    todo = [n for n in pending if matcher.resolve(n) is None] + \
        [n for n in sorted(in_data) if n not in pending]
    for n in [n for n in pending if matcher.resolve(n) is not None]:
        pending.pop(n)
    if not todo:
        return

    st.markdown("#### Locations needing setup")
    for raw in todo:
        from_upload = raw in pending
        label = f"🆕 {raw}" + ("  ·  from this week's upload" if from_upload
                              else f"  ·  in the sheet data, last seen {in_data[raw]:%d/%m/%Y}")
        with st.expander(label, expanded=from_upload):
            if not from_upload:
                st.caption("This name appears in Weekly Membership/Revenue but not in the "
                           "master list, so those rows have no GPM, Stage or Region.")
            _new_location_form(spreadsheet, vl_ws, master, matcher, raw, first_week,
                               pending.get(raw, {}).get("week_end"), clear_cache)


def _new_location_form(spreadsheet, vl_ws, master, matcher, raw, first_week, upload_week,
                       clear_cache):
    k = ingest.location_key(raw)
    mode = st.radio("This is", ["A new location", "Another name for an existing location"],
                    key=f"mode_{raw}", horizontal=True)
    if mode.startswith("Another"):
        sugg = matcher.suggestions(raw)
        opts = sugg + [n for n in master["Location"] if n not in sugg]
        target = st.selectbox("Existing location", opts, key=f"alias_{raw}")
        if st.button("Save mapping", key=f"save_alias_{raw}"):
            try:
                sw.add_aliases(spreadsheet, [(raw, target)])
                clear_cache()
                st.success(f"'{raw}' will be read as {target} in future uploads.")
                st.rerun()
            except Exception as e:
                st.error(f"{e}\n\n{WRITE_HINT}")
        return

    start = first_week.get(k)
    start = start.date() if start is not None else (upload_week or date.today())
    start_calc = sheet_setup.start_is_formula(vl_ws, vl_ws.row_values(1))
    with st.form(f"new_{raw}"):
        name = st.text_input("Location name", ingest.canonical_new_name(raw))
        c1, c2, c3 = st.columns(3)
        vals = {}
        for i, col in enumerate(EDITABLE):
            opts = _options(master, col)
            vals[col] = [c1, c2, c3][i % 3].selectbox(col, opts, key=f"{col}_{raw}",
                                                      index=None, placeholder="Choose…")
        other = st.text_input("Or type a new value, e.g. GPM=Jane Citizen",
                              key=f"other_{raw}", help="Use Field=Value for a value not in the lists.")
        if start_calc:
            st.caption("Location Start and Weeks old are calculated from the first week "
                       "this location has active members.")
        else:
            started = st.date_input("Location start (first week with members)", start,
                                    format="DD/MM/YYYY", key=f"start_{raw}")
        if st.form_submit_button("Add to master list", type="primary"):
            if "=" in other:
                f, v = [x.strip() for x in other.split("=", 1)]
                if f in vals and v:
                    vals[f] = v
            missing = [c for c in EDITABLE if not vals.get(c)]
            if missing:
                st.error("Please choose: " + ", ".join(missing))
                return
            if ingest.location_key(name) in matcher.master:
                st.error(f"{name} is already in the master list.")
                return
            rec = {"Location": name.strip(), **vals}
            if not start_calc:
                rec["Location Start"] = f"{started.day}-{started:%b-%Y}"
            try:
                sw.append_records(vl_ws, [rec])
                if ingest.location_key(name) != k:
                    sw.add_aliases(spreadsheet, [(raw, name.strip())])
                _pending().pop(raw, None)
                clear_cache()
                st.success(f"{name} added to the master list.")
                st.rerun()
            except Exception as e:
                st.error(f"{e}\n\n{WRITE_HINT}")


def _master_editor(vl_ws, vl_headers, master, df_wm, clear_cache):
    st.markdown("#### Master location list")
    view = master.copy()
    if not df_wm.empty:
        latest = df_wm[df_wm["Date"] == df_wm["Date"].max()].set_index(WM_NAME)["# Active members"]
        last_seen = df_wm[df_wm["# Active members"] > 0].groupby(WM_NAME)["Date"].max()
        view["Active members"] = view["Location"].map(latest).fillna(0).astype(int)
        view["Last week with members"] = view["Location"].map(last_seen).dt.strftime("%d/%m/%Y")

    f1, f2, f3 = st.columns(3)
    gpm = f1.multiselect("GPM", _options(master, "GPM"), key="loc_gpm")
    stage = f2.multiselect("Stage", _options(master, "Stage"), key="loc_stage")
    search = f3.text_input("Search", key="loc_search")
    if gpm:
        view = view[view["GPM"].isin(gpm)]
    if stage:
        view = view[view["Stage"].isin(stage)]
    if search:
        view = view[view["Location"].str.contains(search, case=False, regex=False)]

    show = ["Location"] + [c for c in EDITABLE + ["Location Start"] + NUMBER_EDITABLE
                           if c in view.columns] + \
        [c for c in ["Weeks old", "Months old", "Onboarding Week", "Active members",
                     "Last week with members"] if c in view.columns]
    cfg = {c: st.column_config.SelectboxColumn(c, options=_options(master, c))
           for c in EDITABLE if c in view.columns}
    cfg["Location"] = st.column_config.TextColumn("Location", disabled=True)
    if "Royalty Min" in view.columns:
        view["Royalty Min"] = pd.to_numeric(view["Royalty Min"].astype(str).str.replace(
            r"[$,\s]", "", regex=True), errors="coerce")
        cfg["Royalty Min"] = st.column_config.NumberColumn(
            "Royalty Min", min_value=0, format="%,.0f",
            help="Current minimum monthly royalty in the centre's own currency. Blank = 2,200.")
    start_calc = sheet_setup.start_is_formula(vl_ws, vl_headers)
    if start_calc:
        cfg["Location Start"] = st.column_config.Column(
            "Location Start", disabled=True, help="Calculated: first week with active members")
    for c in ["Weeks old", "Months old", "Onboarding Week", "Active members",
              "Last week with members"]:
        cfg[c] = st.column_config.Column(c, disabled=True)
    with st.expander("Add a new option to a list (e.g. Status 'Closed' or a new GPM)"):
        a1, a2, a3 = st.columns([1, 2, 1])
        field = a1.selectbox("List", EDITABLE, key="new_opt_field")
        value = a2.text_input("New value", key="new_opt_value")
        if a3.button("Add option", key="new_opt_add") and value.strip():
            st.session_state.setdefault("extra_options", {}).setdefault(field, set()).add(
                value.strip())
            st.rerun()
    st.caption("Edit cells directly, then save.")
    edited = st.data_editor(view[show], column_config=cfg, hide_index=True,
                            use_container_width=True, key="master_editor")

    changes = []
    orig = view[show]
    for idx in edited.index:
        for c in [c for c in EDITABLE + NUMBER_EDITABLE +
                  ([] if start_calc else ["Location Start"]) if c in show]:
            new, old = edited.at[idx, c], orig.at[idx, c]
            if c in NUMBER_EDITABLE:
                if (pd.isna(new) and pd.isna(old)) or new == old:
                    continue
                new = "" if pd.isna(new) else float(new)
            elif str(new) == str(old):
                continue
            changes.append((int(master.at[idx, "_row"]), vl_headers.index(c) + 1,
                            new, master.at[idx, "Location"], c))
    if changes:
        st.info(f"{len(changes)} unsaved change(s): " +
                "; ".join(f"{loc} {c} → {v}" for _, _, v, loc, c in changes[:8]) +
                (" …" if len(changes) > 8 else ""))
        if st.button("💾 Save changes", type="primary"):
            try:
                sw.update_cells(vl_ws, [(r, c, v) for r, c, v, _, _ in changes])
                clear_cache()
                st.success("Saved.")
                st.rerun()
            except Exception as e:
                st.error(f"{e}\n\n{WRITE_HINT}")


def _data_checks(spreadsheet, df_wm, df_rv, clear_cache):
    st.markdown("#### Data checks")

    dups = []
    for label, df in (("Weekly Membership", df_wm), ("Revenue", df_rv)):
        if not df.empty and "Date - Week/Year" in df.columns:
            d = ingest.duplicate_weeks(df, WM_NAME)
            dups.extend({"Tab": label, "Location": r[WM_NAME], "Week": r["Date - Week/Year"],
                         "Rows": r["Rows"]} for _, r in d.iterrows())
    if dups:
        st.warning(f"{len(dups)} location/week pairs appear more than once. This usually "
                   "means two sites (e.g. Belmont and Belmont WA, or Epping and Epping VIC) "
                   "were pasted under one name. Correct the name on the wrong row in the Sheet.")
        st.dataframe(pd.DataFrame(dups), hide_index=True, use_container_width=True)
    else:
        st.success("No location appears twice in the same week.")

    _nz_gst_fix(spreadsheet, clear_cache)


def _nz_gst_fix(spreadsheet, clear_cache):
    ws = spreadsheet.worksheet("Revenue")
    headers, rows = sw.read_tab(ws)
    need = ["Location", "Gross Revenue", "Net Revenue", "Country"]
    if not all(h in headers for h in need):
        return
    df = pd.DataFrame([r + [""] * (len(headers) - len(r)) for r in rows], columns=headers)
    df["_row"] = range(2, len(df) + 2)
    cand = ingest.nz_gst_candidates(df)
    if cand.empty:
        st.success("No NZ revenue rows use the 10% GST rate.")
        return

    st.warning(f"{len(cand)} NZ revenue rows have net revenue calculated as gross ÷ 1.1. "
               "NZ GST is 15%, so net should be gross ÷ 1.15.")
    summary = cand.groupby("Location").agg(
        Rows=("_row", "size"), Current_net=("_net", "sum"), Corrected_net=("New Net", "sum"))
    summary["Difference"] = summary["Corrected_net"] - summary["Current_net"]
    st.dataframe(summary.round(0), use_container_width=True)
    locs = st.multiselect("Locations to correct", summary.index.tolist(),
                          default=summary.index.tolist(), key="gst_locs")
    if st.button(f"Correct NZ net revenue for {len(locs)} location(s)", disabled=not locs):
        todo = cand[cand["Location"].isin(locs)]
        net_col = headers.index("Net Revenue") + 1
        updates = [(int(r["_row"]), net_col, r["New Net"]) for _, r in todo.iterrows()]
        # Per-row values (not formulas) that depend on net need recalculating too.
        formulas = ws.get(value_render_option="FORMULA")
        for h, denom in (("Revenue per Session", "Total Sessions"),
                         ("Revenue per Student", "# Active Students")):
            if h not in headers or denom not in headers:
                continue
            c, dc = headers.index(h), headers.index(denom)
            for _, r in todo.iterrows():
                cell = formulas[r["_row"] - 1][c] if c < len(formulas[r["_row"] - 1]) else ""
                if not str(cell).startswith("="):
                    d = ingest.parse_number(r[headers[dc]])
                    updates.append((int(r["_row"]), c + 1, round(r["New Net"] / d, 2) if d else 0))
        try:
            sw.update_cells(ws, updates)
            clear_cache()
            st.success(f"Corrected {len(todo)} rows.")
            st.rerun()
        except Exception as e:
            st.error(f"{e}\n\n{WRITE_HINT}")


# ── Sheet setup (one-off maintenance) ─────────────────────────────────────────
def page_sheet_setup(spreadsheet, df_wm, df_rv, clear_cache):
    st.markdown('<div class="report-title">Sheet Setup</div>', unsafe_allow_html=True)
    _subtitle("One-off changes to the Google Sheet itself. Run them on a test copy first.")
    st.info(f"Connected to: **{spreadsheet.title}**")
    backup = st.checkbox("I've downloaded a backup of this Sheet (File → Download → Excel)",
                         key="setup_backup")

    st.markdown("#### Consistent formatting")
    st.caption("Every tab: Arial 10 and rows aligned to the middle. Tabs that aren't a Sheets "
               "table also get the same dark header row (frozen), alternating row colours, "
               "number formats ($, dates, decimals) and fitted column widths. Only formatting "
               "changes; no values.")
    if st.button("Apply formatting", disabled=not backup, key="setup_format"):
        try:
            report = sheet_setup.apply_formatting(spreadsheet)
            st.success("Formatting applied.")
            st.dataframe(pd.DataFrame(report, columns=["Tab", "Applied"]), hide_index=True,
                         use_container_width=True)
        except Exception as e:
            st.error(f"Formatting failed: {e}")

    st.markdown("#### Vlookup: Location Start from Weekly Membership")
    st.caption("Sets Location Start to the first week each location had more than 0 active "
               "members in Weekly Membership (a formula, so it stays correct), unless you type a "
               "date in the 'Start Override' column (added as the last column if it isn't there; "
               "your typed dates are never changed). Makes Weeks "
               "old count from Location Start, with the start week as week 1 (Closed locations "
               "stop at their last week with members). Locations with no active members yet show "
               "blank. New locations pick up both formulas automatically. Also converts any "
               "Weekly Membership or Revenue dates stored as text into real dates.")
    if st.button("Set Location Start from data", disabled=not backup, key="setup_start"):
        try:
            for line in sheet_setup.link_location_start(spreadsheet):
                st.write("• " + line)
            clear_cache()
            broken = sheet_setup.broken_formulas(spreadsheet)
            if broken:
                st.error("Some formulas now show #REF!: " +
                         ", ".join(f"{t} ({n} cells)" for t, n in broken.items()) +
                         ". Restore from the backup or send me a screenshot.")
            else:
                st.success("Done. No broken formulas found in any tab.")
        except Exception as e:
            st.error(f"The change failed: {e}")

    st.markdown("#### Vlookup: Weeks old instead of Months old")
    st.caption("Replaces 'Months old' with a 'Weeks old' formula per location: week 1 is the "
               "first week the location had active members in Weekly Membership, counted to "
               "the latest week in the Sheet. Removes 'Onboarding Week' and 'Onboarding "
               "Members' from Vlookup, and the 'Age (Months)', 'Onboarding week' and "
               "'Onboarding Members' columns from Weekly Membership and Revenue. The dashboard "
               "works out age in months and onboarding from Weeks old.")
    if st.button("Switch to Weeks old", disabled=not backup, key="setup_weeks"):
        try:
            for line in sheet_setup.switch_to_weeks_old(spreadsheet):
                st.write("• " + line)
            clear_cache()
            broken = sheet_setup.broken_formulas(spreadsheet)
            if broken:
                st.error("Some formulas now show #REF!: " +
                         ", ".join(f"{t} ({n} cells)" for t, n in broken.items()) +
                         ". Restore from the backup or send me a screenshot.")
            else:
                st.success("Done. No broken formulas found in any tab.")
        except Exception as e:
            st.error(f"The change failed: {e}")


# ── Membership Composition upload ─────────────────────────────────────────────
def ensure_rrp_tab(spreadsheet):
    """Create the RRP tab with HQ's default prices if it doesn't exist. True if created."""
    import gspread
    try:
        spreadsheet.worksheet(mc.RRP_TAB)
        return False
    except gspread.WorksheetNotFound:
        ws = spreadsheet.add_worksheet(mc.RRP_TAB, rows=50, cols=len(mc.RRP_HEADERS))
        ws.update([mc.RRP_HEADERS], "A1")
        ws.append_rows([[r[h] for h in mc.RRP_HEADERS] for r in mc.DEFAULT_RRP],
                       value_input_option="RAW")
        return True


def _remove_composition_week(spreadsheet, clear_cache):
    """Delete one week from the Membership Composition tab, after a confirmation tick."""
    import gspread
    try:
        ws = spreadsheet.worksheet(mc.TAB)
        headers, existing = sw.read_tab(ws)
    except gspread.WorksheetNotFound:
        return
    if "Week ending" not in headers or not existing:
        return
    wi, li = headers.index("Week ending"), headers.index("Location")
    weeks = {}
    for n, r in enumerate(existing, start=2):            # sheet row numbers (row 1 = headers)
        label = r[wi].strip().lstrip("'") if len(r) > wi else ""
        if label:
            weeks.setdefault(label, []).append((n, r[li] if len(r) > li else ""))
    with st.expander("🗑 Remove a week"):
        st.caption("Deletes every centre's rows for one week from the 'Membership Composition' "
                   "tab, e.g. a week uploaded from an incomplete export. This can't be undone; "
                   "upload the export again to put it back.")
        pick = st.selectbox("Week ending", sorted(weeks, reverse=True), key="comp_rm_week",
                            format_func=lambda d: pd.Timestamp(d).strftime("%d/%m/%Y"))
        rows = weeks[pick]
        st.caption(f"{len(rows)} plan rows for {len({loc for _, loc in rows})} centres.")
        ok = st.checkbox(f"Yes, permanently delete week ending "
                         f"{pd.Timestamp(pick):%d/%m/%Y}", key="comp_rm_ok")
        if st.button("Delete this week", disabled=not ok, key="comp_rm_btn"):
            try:
                sw.delete_rows(ws, [n for n, _ in rows])
                clear_cache()
                st.success(f"Week ending {pd.Timestamp(pick):%d/%m/%Y} removed "
                           f"({len(rows)} rows).")
            except Exception as e:
                st.error(f"Deleting from the Sheet failed: {e}\n\n{WRITE_HINT}")


def page_composition_upload(spreadsheet, df_wm, df_rv, clear_cache):
    st.markdown('<div class="report-title">Membership Composition Upload</div>',
                unsafe_allow_html=True)
    _subtitle("Drop in the portal's Membership Composition export (CSV, all centres) each "
              "week. Each centre's plans are saved to the 'Membership Composition' tab.")

    _remove_composition_week(spreadsheet, clear_cache)
    f = st.file_uploader("Membership Composition CSV", type=["csv"], key="comp_file")
    if not f:
        st.info("Upload the week's export to see a preview. Nothing is written to the Sheet "
                "until you confirm.")
        return
    try:
        data = mc.read_export(f.getvalue())
    except mc.CompositionError as e:
        st.error(str(e))
        return
    try:
        _, _, master = _load_master(spreadsheet)
        aliases = sw.read_aliases(spreadsheet)
    except Exception as e:
        st.error(f"Could not read the master location list: {e}")
        return

    week = st.date_input("Week ending", value=data["week_end"] or date.today(),
                         format="DD/MM/YYYY", key="comp_week")
    if not data["week_end"]:
        st.warning("The file has no date. Check the week ending above.")
    rows = data["rows"]
    names = sorted(rows["Centre"].unique())
    st.caption(f"{len(names)} centres with members"
               + (f"; {len(data['empty'])} listed with none" if data["empty"] else "") + ".")

    found, sugg = mc.match_centres(names, master, aliases)
    extra_aliases, left_out = {}, set()
    if sugg:
        st.markdown("#### Centres not in the master list")
        st.caption("Pick the location each name refers to, or leave it out. A mapping you "
                   "choose is remembered for future uploads.")
        all_names = master["Location"].tolist()
        SKIP, CHOOSE = "Leave out this week", "— choose —"
        for n, s in sugg.items():
            opts = [CHOOSE] + s + [SKIP] + [x for x in all_names if x not in s]
            c1, c2 = st.columns([2, 3])
            c1.markdown(f"**{n}**")
            choice = c2.selectbox("Maps to", opts, key=f"comp_map_{n}",
                                  label_visibility="collapsed")
            if choice == SKIP:
                left_out.add(n)
            elif choice != CHOOSE:
                extra_aliases[ingest.scoped_alias(mc.CRM, n)] = choice
                found[n] = choice
    unresolved = [n for n, loc in found.items() if not loc and n not in left_out]

    by_loc = {}
    for n, loc in found.items():
        if loc:
            by_loc.setdefault(loc, []).append(n)
    clash = {loc: ns for loc, ns in by_loc.items() if len(ns) > 1}
    for loc, ns in clash.items():
        st.error(f"{' and '.join(ns)} both map to {loc}. Map one of them to another location.")

    st.markdown("#### Preview")
    monthly = mc.looks_monthly(rows)
    if monthly is not None and not monthly.empty:
        st.warning("Some group prices are over $" + f"{mc.LOOKS_MONTHLY} a session, so they look "
                   "like monthly prices: " + ", ".join(sorted(monthly["Centre"].unique())) +
                   ". The export should be weekly; check it with the CRM team before saving.")
    prev = mc.prepare(pd.DataFrame(mc.records(rows, found, week)))
    if not prev.empty:
        view = mc.group_table(prev, None, mc.rrp_table())
        frozen = prev[prev["Freeze"]].groupby("Location")["Members"].sum()
        view["Under $10"] = view["Location"].map(frozen).fillna(0).astype(int)
        st.dataframe(view[["Centre", "Country", "Members", "ARPM", "Revenue per session",
                           "Under $10"]].sort_values("Centre"), hide_index=True,
                     width="stretch",
                     column_config={c: st.column_config.NumberColumn(c, format="%.2f")
                                    for c in ["ARPM", "Revenue per session"]})
        st.caption("Weekly prices in each centre's own currency. "
                   f"'Under ${mc.FREEZE_BELOW}' = freeze fee or discretionary amount: kept in "
                   "totals, left out of the plan rows.")
        odd = prev[prev["Freeze"]]
        if not odd.empty:
            with st.expander(f"Prices under ${mc.FREEZE_BELOW} to check ({len(odd)})"):
                st.dataframe(odd[["Location", "Type", "Sessions/week", "Members",
                                  "Weekly price"]], hide_index=True, width="stretch")

    label = week.isoformat()
    try:
        headers, existing = sw.read_tab(spreadsheet.worksheet(mc.TAB))
        wi = headers.index("Week ending")
        if any(len(r) > wi and r[wi].strip().lstrip("'") == label for r in existing):
            st.info(f"The Sheet already has {week:%d/%m/%Y}. Centres in this upload will be "
                    "replaced, not duplicated.")
    except Exception:
        pass

    if unresolved:
        st.warning("Choose what these names map to: " + ", ".join(unresolved))
    recs = mc.records(rows, found, week)
    blocked = bool(unresolved) or bool(clash) or not recs
    if st.button(f"✅ Confirm and write week ending {week:%d/%m/%Y} to the Sheet",
                 type="primary", disabled=blocked):
        try:
            with st.spinner("Writing to the Sheet..."):
                if extra_aliases:
                    sw.add_aliases(spreadsheet, list(extra_aliases.items()))
                ws = sw.get_or_add_tab(spreadsheet, mc.TAB, mc.HEADERS)
                deleted, added = sw.replace_week(ws, recs, "Location", label,
                                                 key_header="Week ending")
                rrp_added = ensure_rrp_tab(spreadsheet)
            clear_cache()
            st.success(f"Week ending {week:%d/%m/%Y} written: {added} plan rows for "
                       f"{len(by_loc)} centres ({deleted} earlier rows for this week replaced).")
            if rrp_added:
                st.info("Added an 'RRP' tab with HQ's prices from 1 July 2026. Edit it there "
                        "when prices change.")
        except Exception as e:
            st.error(f"Writing to the Sheet failed: {e}\n\n{WRITE_HINT}")
    elif blocked:
        st.caption("Resolve the items above to enable writing.")


# ── Franchise Model upload ─────────────────────────────────────────────────────
def _now_label():
    from datetime import datetime
    from zoneinfo import ZoneInfo
    return datetime.now(ZoneInfo("Australia/Sydney")).strftime("%d/%m/%Y %I:%M %p")


def _readiness_table(rows):
    ready = fin.readiness(rows)
    counts = {}
    for r in rows:
        counts[r["Model"]] = counts.get(r["Model"], 0) + 1
    st.dataframe(pd.DataFrame([{"Model": m, "Inputs": counts[m],
                                "Status": "Ready" if not p else f"Not ready: {len(p)} to fix"}
                               for m, p in ready.items()]),
                 hide_index=True, width="stretch")
    for m, p in ready.items():
        if p:
            with st.expander(f"{m}: what to fix ({len(p)})"):
                st.markdown("\n".join(f"- {x}" for x in p[:60]) +
                            (f"\n- … and {len(p) - 60} more" if len(p) > 60 else ""))
    return ready


def page_franchise_upload(spreadsheet, df_wm, df_rv, clear_cache):
    st.markdown('<div class="report-title">Franchise Model Upload</div>', unsafe_allow_html=True)
    _subtitle("Upload the franchise model assumptions workbook (.xlsx). From Google Sheets: "
              "File → Download → Microsoft Excel. The Franchise Model report uses the latest "
              "upload; the one before it is kept so you can step back.")
    try:
        versions = fin.read_versions(spreadsheet)
    except Exception as e:
        st.error(f"Could not read the '{fin.TAB}' tab: {e}")
        return
    cur_v, cur_rows, cur_when = fin.latest(versions)
    if cur_v:
        ready = [m for m, p in fin.readiness(cur_rows).items() if not p]
        st.caption(f"In use now: upload {cur_v} from {cur_when} · ready: "
                   + (", ".join(ready) if ready else "none"))
    else:
        st.caption("No model uploaded yet.")

    f = st.file_uploader("Assumptions workbook", type=["xlsx"], key="fm_file")
    if f:
        try:
            rows, problems = fin.read_workbook(f.getvalue())
        except fin.InputsError as e:
            st.error(str(e))
            return
        if problems:
            st.error("Fix these in the workbook and upload it again:\n" +
                     "\n".join(f"- {m}{' · ' + v if v else ''}: {msg}"
                                for m, v, msg in problems))
        st.markdown("#### Models in this file")
        ready = _readiness_table(rows)
        st.markdown("#### Changes since the upload in use")
        if not cur_v:
            st.caption("First upload: everything is new.")
        else:
            ch = fin.changes(cur_rows, rows)
            if ch:
                st.dataframe(pd.DataFrame(ch, columns=["Model", "Input", "Changed", "Was", "Now"])
                             .astype(str), hide_index=True, width="stretch")
            else:
                st.caption("No changes: the values are the same as the upload in use.")
        if not any(not p for p in ready.values()):
            st.warning("No model is ready yet. You can still save it, but the report needs at "
                       "least one ready model.")
        if st.button("✅ Save this upload", type="primary", disabled=bool(problems),
                     key="fm_save"):
            try:
                with st.spinner("Writing to the Sheet..."):
                    v = fin.save_version(spreadsheet, rows, _now_label())
                clear_cache()
                st.success(f"Saved as upload {v}. The Franchise Model report now uses it.")
            except Exception as e:
                st.error(f"Writing to the Sheet failed: {e}\n\n{WRITE_HINT}")
    else:
        st.info("Upload the workbook to check it and see what changed. Nothing is written "
                "until you click Save.")

    if len(versions) >= 2:
        prev = sorted(versions)[-2]
        with st.expander("Step back to the previous upload"):
            when = versions[prev][0].get("Uploaded", "")
            st.caption(f"Upload {prev} from {when}. Restoring saves it again as the newest "
                       "upload; the one in use now is kept as the previous one.")
            if st.button("Restore the previous upload", key="fm_restore"):
                try:
                    with st.spinner("Writing to the Sheet..."):
                        v = fin.save_version(spreadsheet, versions[prev], _now_label())
                    clear_cache()
                    st.success(f"Restored as upload {v}.")
                except Exception as e:
                    st.error(f"Writing to the Sheet failed: {e}\n\n{WRITE_HINT}")
