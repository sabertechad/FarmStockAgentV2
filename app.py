    for row in rows[:7]:
        for v in row:
            d = parse_date(v)
            if d is not None: return d
    # F09 tabs sometimes have only DD-MM in the tab name; the actual date is usually in row 1-4.
    m = re.search(r"^(\d{1,2})-(\d{1,2})$", ws.title.strip())
    if m:
        day, month = map(int, m.groups())
        for row in rows[:7]:
            for v in row:
                if isinstance(v, datetime): return pd.Timestamp(date(v.year, month, day))
        # infer year from a dated sheet in the same workbook is handled by the caller
    return None


def load_stock(upload):
    wb = load_workbook(io.BytesIO(upload.getvalue()), read_only=True, data_only=True)
    records, notes, unresolved = [], [], []
    sheet_days = {}
    # First pass: establish year for F09 tab names that do not carry one.
    for ws in wb.worksheets:
        top = list(ws.iter_rows(min_row=1, max_row=min(7, ws.max_row), values_only=True))
        d = stock_date(ws, top)
        if d is not None: sheet_days[ws.title] = d
    years = [d.year for d in sheet_days.values()]
    inferred_year = max(set(years), key=years.count) if years else datetime.now().year
    for ws in wb.worksheets:
        top = list(ws.iter_rows(min_row=1, max_row=min(8, ws.max_row), values_only=True))
        day = sheet_days.get(ws.title)
        if day is None:
            m = re.search(r"^(\d{1,2})-(\d{1,2})", ws.title.strip())
            if m:
                dd, mm = map(int, m.groups())
                try: day = pd.Timestamp(date(inferred_year, mm, dd))
                except ValueError: pass
        header_idx = None
        for i, row in enumerate(top):
            joined = " ".join(norm(v) for v in row if v is not None)
            if "DESIGNATIONS" in joined and ("STOCK" in joined or "SORTIE" in joined):
                header_idx = i
                break
        if header_idx is None:
            notes.append(f"{ws.title}: en-tête DESIGNATIONS introuvable")
            continue
