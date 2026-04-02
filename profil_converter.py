"""
=============================================================
  Uniwersalny konwerter danych energetycznych → Profil 8760h
  v2.0
=============================================================
Obsługiwane formaty:
  A – Tauron/OSD 15-min długi  (Nr platnika | Data i godzina | Wartosc)
  B – Power SCADA miesięczny szeroki  (96 kolumn/dzień, wiele sekcji)
  C – OSD Raport przetworzonych  (H01-H24, jednostka MWh)
  D – PROMET godzinowy  (Data + Godzina hh:00 + P+/P-)
  E – PROMET 15-min  (Data + Godzina hh:14/hh:29... + P+/P-)
  F – PROMET moce_godzinowe  (arkusze TR1/TR2, 2 bloki 12h)
=============================================================
"""

import os, re, sys, warnings
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font

warnings.filterwarnings('ignore')


# ══════════════════════════════════════════════════════════════
#  NARZĘDZIA POMOCNICZE
# ══════════════════════════════════════════════════════════════

def _ask(question, options=None, default=None):
    print(f"\n❓  {question}")
    if options:
        for i, o in enumerate(options, 1):
            print(f"    {i}. {o}")
        while True:
            ans = input("    Wybór: ").strip()
            if ans.isdigit() and 1 <= int(ans) <= len(options):
                return options[int(ans)-1]
            if ans in options:
                return ans
            if not ans and default is not None:
                return default
    else:
        val = input(f"    Odpowiedź [{default}]: ").strip()
        return val if val else default


def _read_xlsx(path, nrows=None):
    """Czyta xlsx lub konwertuje xls → xlsx (via LibreOffice)."""
    if path.lower().endswith('.xls'):
        out_dir = '/home/claude'
        base = os.path.splitext(os.path.basename(path))[0]
        converted = os.path.join(out_dir, base + '.xlsx')
        if not os.path.exists(converted):
            os.system(f'libreoffice --headless --convert-to xlsx "{path}" '
                      f'--outdir "{out_dir}" 2>/dev/null')
        path = converted
    return pd.read_excel(path, sheet_name=None, header=None, nrows=nrows)


def _txt(df):
    """Spłaszcza DataFrame do tekstu (do wykrywania formatu)."""
    return ' '.join(str(v) for v in df.values.flatten() if pd.notna(v))


def _save_profile(profile, path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Profil'
    for c, h in enumerate(['timestamp', 'production', 'consumption'], 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = Font(bold=True, name='Calibri', size=11)
    for r, row in profile.iterrows():
        ws.cell(row=r+2, column=1, value=row['timestamp'].strftime('%Y-%m-%d %H:%M'))
        ws.cell(row=r+2, column=2, value=round(float(row.get('production', 0)), 4))
        ws.cell(row=r+2, column=3, value=round(float(row['consumption']), 4))
    for col, w in [('A', 18), ('B', 14), ('C', 14)]:
        ws.column_dimensions[col].width = w
    wb.save(path)
    print(f"\n✅  Zapisano: {path}")
    print(f"    Zakres : {profile.timestamp.iloc[0].strftime('%Y-%m-%d')} → "
          f"{profile.timestamp.iloc[-1].strftime('%Y-%m-%d')}")
    print(f"    Consumption: {profile.consumption.sum():,.1f} kWh  |  "
          f"Production: {profile.get('production', pd.Series([0])).sum():,.1f} kWh")


def _window_8760(df, n=8760):
    """Zwraca ostatnie n godzin z ciągłej siatki godzinowej."""
    df = df.sort_values('timestamp').reset_index(drop=True)
    last  = df['timestamp'].max()
    first = last - pd.Timedelta(hours=n - 1)
    grid  = pd.DataFrame({'timestamp': pd.date_range(first, last, freq='h')})
    idx   = df.set_index('timestamp')
    grid['consumption'] = grid['timestamp'].map(idx['consumption']).fillna(0)
    grid['production']  = grid['timestamp'].map(
        idx['production'] if 'production' in idx.columns else pd.Series(dtype=float)
    ).fillna(0)
    assert len(grid) == n, f"Oczekiwano {n} wierszy, mam {len(grid)}"
    return grid


# ══════════════════════════════════════════════════════════════
#  WYKRYWANIE FORMATU
# ══════════════════════════════════════════════════════════════

FORMAT_NAMES = {
    'A': 'Tauron/OSD 15-min długi',
    'B': 'Power SCADA miesięczny szeroki',
    'C': 'OSD Raport przetworzonych (H01-H24, MWh)',
    'D': 'PROMET godzinowy (Data+Godzina+P+/P-)',
    'E': 'PROMET 15-min (Data+Godzina+P+/P-)',
    'F': 'PROMET moce_godzinowe (TR1/TR2)',
    '?': 'Nieznany',
}


def detect_format(sheets_dict):
    """
    Przyjmuje dict {arkusz: DataFrame} (pierwsze ~20 wierszy).
    Zwraca dict {arkusz: kod_formatu}.
    """
    result = {}
    for sh, df in sheets_dict.items():
        if df is None or df.empty:
            result[sh] = '?'
            continue
        t = _txt(df)
        if 'Nr platnika' in t and 'Data i godzina' in t:
            result[sh] = 'A'
        elif 'Power SCADA' in t and '[kWh]' in t:
            result[sh] = 'B'
        elif 'Raport danych przetworzonych' in t and 'H01' in t:
            result[sh] = 'C'
        elif ('Zbiorcze profile energii' in t or 'P+ [kWh]' in t) and 'Godzina' in t:
            times = [str(v) for v in df.values.flatten()
                     if re.match(r'^\d{2}:\d{2}$', str(v))]
            is15 = any(re.match(r'^\d{2}:[1-4][059]$', t2) for t2 in times[:20])
            result[sh] = 'E' if is15 else 'D'
        elif 'Moce godzinowe' in t and 'Godziny' in t:
            result[sh] = 'F'
        else:
            result[sh] = '?'
    return result


# ══════════════════════════════════════════════════════════════
#  FORMAT A – Tauron/OSD 15-min długi
# ══════════════════════════════════════════════════════════════

def parse_A(df):
    d = df.copy()
    d.columns = [str(c).strip() for c in d.iloc[0]]
    d = d.iloc[1:].reset_index(drop=True)
    ts_col  = next(c for c in d.columns if 'Data' in c)
    val_col = next(c for c in d.columns if 'Wartosc' in c or 'wartość' in c.lower())
    rod_col = next((c for c in d.columns if 'Rodzaj' in c), None)

    d[ts_col]  = pd.to_datetime(d[ts_col], errors='coerce')
    d[val_col] = pd.to_numeric(d[val_col], errors='coerce')
    d = d.dropna(subset=[ts_col, val_col])

    if rod_col:
        types     = d[rod_col].dropna().unique().tolist()
        consumed  = [t for t in types if 'pobrana' in str(t).lower()]
        produced  = [t for t in types if 'oddana'  in str(t).lower()]
        con = d[d[rod_col].isin(consumed)] if consumed else d
        pro = d[d[rod_col].isin(produced)] if produced else pd.DataFrame()
    else:
        con, pro = d, pd.DataFrame()

    con_h = con.groupby(con[ts_col].dt.floor('h'))[val_col].sum()
    if not pro.empty:
        pro_h = pro.groupby(pro[ts_col].dt.floor('h'))[val_col].sum()
        r = con_h.rename('consumption').to_frame().join(pro_h.rename('production'), how='outer').fillna(0)
    else:
        r = con_h.rename('consumption').to_frame()
        r['production'] = 0.0
    r = r.reset_index().rename(columns={ts_col: 'timestamp'})
    r.columns = ['timestamp'] + list(r.columns[1:])
    return r.sort_values('timestamp').reset_index(drop=True)


# ══════════════════════════════════════════════════════════════
#  FORMAT B – Power SCADA miesięczny szeroki
# ══════════════════════════════════════════════════════════════

def _b_sections(df):
    """Zwraca listę {row, name} dla każdego bloku [kWh]."""
    secs = []
    for i in range(len(df)):
        if str(df.iloc[i, 0]).strip() != '[kWh]':
            continue
        name = f'Sekcja_{len(secs)+1}'
        for back in range(1, 10):
            if i - back < 0:
                break
            line = ' '.join(df.iloc[i-back].dropna().astype(str).tolist())
            m = re.search(r'PZO_Sekcja\d+', line)
            if m:
                name = m.group(0)
                break
            if any(k in line for k in ['Miernik', 'PZO', 'Sekcja']):
                name = line[:60].strip()
                break
        secs.append({'row': i, 'name': name})
    return secs


def _b_parse_one(df, start_row, end_row):
    """Parsuje jeden blok sekcji. start_row = wiersz [kWh]."""
    headers = [(j, str(v).strip()) for j, v in enumerate(df.iloc[start_row])
               if pd.notna(v) and str(v).strip() not in ('nan', '[kWh]', '')]
    # hour = int przed ':'
    hour_map = {}
    for j, lbl in headers:
        m = re.match(r'^(\d+):', lbl)
        if m:
            hour_map[j] = int(m.group(1))

    records = []
    for i in range(start_row + 1, end_row):
        ds = str(df.iloc[i, 0]).strip()
        if not re.match(r'\d{4}-\d{2}-\d{2}', ds):
            continue
        try:
            date = pd.Timestamp(ds)
        except Exception:
            continue
        acc = {}
        for col_j, h in hour_map.items():
            v = pd.to_numeric(df.iloc[i, col_j], errors='coerce')
            if not pd.isna(v):
                acc[h] = acc.get(h, 0.0) + v
        for h, total in acc.items():
            records.append({'timestamp': date + pd.Timedelta(hours=h), 'consumption': total})
    return pd.DataFrame(records) if records else pd.DataFrame(columns=['timestamp', 'consumption'])


def parse_B(df, sections='all'):
    """
    sections: 'all' | 'first' | 'second' | list[int 0-based]
    Zwraca godzinową ramkę consumption.
    """
    secs = _b_sections(df)
    if not secs:
        raise ValueError("Brak bloku [kWh]")

    if   sections == 'all':    idx = list(range(len(secs)))
    elif sections == 'first':  idx = [0]
    elif sections == 'second': idx = [1] if len(secs) > 1 else [0]
    elif isinstance(sections, list): idx = sections
    else: idx = list(range(len(secs)))

    parts = []
    for i in idx:
        end = secs[i+1]['row'] - 3 if i+1 < len(secs) else len(df)
        ts  = _b_parse_one(df, secs[i]['row'], end)
        if not ts.empty:
            parts.append(ts.set_index('timestamp')['consumption'])

    if not parts:
        raise ValueError("Brak danych w wybranych sekcjach")

    combined = parts[0]
    for p in parts[1:]:
        combined = combined.add(p, fill_value=0)

    r = combined.rename('consumption').reset_index()
    r['production'] = 0.0
    return r.sort_values('timestamp').reset_index(drop=True)


def merge_B(paths, sections='all'):
    """Scala wiele plików miesięcznych Power SCADA."""
    dfs = []
    for path in sorted(paths):
        fname = os.path.basename(path)
        try:
            raw   = _read_xlsx(path)
            df    = list(raw.values())[0]
            secs  = _b_sections(df)
            names = [s['name'] for s in secs]
            ts    = parse_B(df, sections=sections)
            print(f"    ✓ {fname}: {len(ts):5}h  "
                  f"{ts.timestamp.min().date()} → {ts.timestamp.max().date()}  "
                  f"| sekcje: {names}")
            dfs.append(ts)
        except Exception as e:
            print(f"    ✗ {fname}: {e}")

    if not dfs:
        raise ValueError("Żaden plik B nie dał danych")

    merged = (pd.concat(dfs)
                .sort_values('timestamp')
                .drop_duplicates('timestamp', keep='last')
                .reset_index(drop=True))
    print(f"\n    📊 Scalone: {len(merged)}h  "
          f"{merged.timestamp.min().date()} → {merged.timestamp.max().date()}")
    return merged


# ══════════════════════════════════════════════════════════════
#  FORMAT C – OSD Raport przetworzonych H01-H24 (MWh)
# ══════════════════════════════════════════════════════════════

def parse_C(df):
    hr = next((i for i in range(len(df))
               if 'H01' in df.iloc[i].astype(str).values), None)
    if hr is None:
        raise ValueError("Brak wiersza H01")

    cols   = list(df.iloc[hr])
    date_j = next(j for j, c in enumerate(cols)
                  if re.search(r'DOBA|PPE_G', str(c)))
    h_map  = {str(c): j for j, c in enumerate(cols)
              if re.match(r'^H\d{2}[A]?$', str(c))}

    records = []
    for i in range(hr + 1, len(df)):
        try:
            date = pd.to_datetime(df.iloc[i, date_j])
        except Exception:
            continue
        for hname, j in h_map.items():
            v = pd.to_numeric(df.iloc[i, j], errors='coerce')
            if pd.isna(v):
                continue
            hour = int(re.sub(r'\D', '', hname)) - 1  # H01→0, H24→23
            records.append({'timestamp': date + pd.Timedelta(hours=hour),
                            'kwh': v * 1000})           # MWh → kWh

    r = (pd.DataFrame(records)
           .groupby('timestamp')['kwh'].sum()
           .rename('consumption').reset_index())
    r['production'] = 0.0
    return r.sort_values('timestamp').reset_index(drop=True)


# ══════════════════════════════════════════════════════════════
#  FORMAT D/E – PROMET (godzinowy lub 15-min)
# ══════════════════════════════════════════════════════════════

def parse_DE(df):
    """Obsługuje oba warianty D i E – agreguje do godzin."""
    data = df.iloc[7:, [0, 2, 3, 4]].copy()
    data.columns = ['Data', 'Godzina', 'P+', 'P-']
    data['Data'] = pd.to_datetime(data['Data'], errors='coerce')
    data = data[data['Data'].notna()]
    if data.empty:
        return pd.DataFrame(columns=['timestamp', 'consumption', 'production'])
    data['H']  = (data['Godzina'].astype(str).str.extract(r'^(\d+):', expand=False)
                                 .pipe(pd.to_numeric, errors='coerce').fillna(0).astype(int))
    data['timestamp'] = data['Data'] + pd.to_timedelta(data['H'], unit='h')
    data['P+'] = pd.to_numeric(data['P+'], errors='coerce').fillna(0)
    data['P-'] = pd.to_numeric(data['P-'], errors='coerce').fillna(0)
    r = (data.groupby('timestamp')[['P+', 'P-']].sum()
              .rename(columns={'P+': 'consumption', 'P-': 'production'})
              .reset_index())
    return r.sort_values('timestamp').reset_index(drop=True)


# ══════════════════════════════════════════════════════════════
#  FORMAT F – PROMET moce_godzinowe (TR1/TR2, dwa bloki 12h)
# ══════════════════════════════════════════════════════════════

def parse_F(sheets_dict, combine='sum'):
    """
    Parsuje wszystkie arkusze formatu F.
    combine: 'sum' | 'first' | 'second' | nazwa_arkusza
    """
    results = {}

    for sh, df in sheets_dict.items():
        if df is None or df.empty:
            continue
        if 'Moce godzinowe' not in _txt(df):
            continue

        # Rok z 'za okres …-RRRR-…'
        year = 2024
        for i in range(6):
            line = ' '.join(df.iloc[i].dropna().astype(str).tolist())
            m = re.search(r'za okres\D+(\d{4})', line)
            if m:
                year = int(m.group(1))
                break

        # Bloki nagłówkowe: wiersze z hh:00
        header_blocks = []
        for i in range(len(df)):
            hc = {}
            for j, v in enumerate(df.iloc[i]):
                m2 = re.match(r'^(\d{1,2}):00$', str(v).strip())
                if m2:
                    hc[j] = int(m2.group(1)) - 1   # 1:00→0 … 24:00→23
            if hc:
                header_blocks.append((i, hc))

        if not header_blocks:
            continue

        records = []
        for b_idx, (hdr_row, hour_cols) in enumerate(header_blocks):
            end = header_blocks[b_idx+1][0] if b_idx+1 < len(header_blocks) else len(df)
            for i in range(hdr_row+1, end):
                ds = str(df.iloc[i, 0]).strip()
                m3 = re.match(r'(\d{2})-(\d{2})', ds)
                if not m3:
                    continue
                try:
                    date = pd.Timestamp(f'{year}-{m3.group(2)}-{m3.group(1)}')
                except Exception:
                    continue
                for col_j, h in hour_cols.items():
                    v = pd.to_numeric(df.iloc[i, col_j], errors='coerce')
                    if not pd.isna(v):
                        records.append({
                            'timestamp':   date + pd.Timedelta(hours=h),
                            'consumption': v
                        })

        if records:
            ts_df = (pd.DataFrame(records)
                       .groupby('timestamp')['consumption'].sum()
                       .reset_index())
            ts_df['production'] = 0.0
            results[sh] = ts_df
            print(f"    Arkusz {sh}: {len(ts_df):5}h  "
                  f"{ts_df.timestamp.min().date()} → {ts_df.timestamp.max().date()}")

    if not results:
        raise ValueError("Brak danych FORMAT F")

    vals = list(results.values())
    if len(vals) == 1 or combine == 'first':
        return vals[0].sort_values('timestamp').reset_index(drop=True)
    if combine == 'second':
        return vals[1].sort_values('timestamp').reset_index(drop=True)
    if combine in results:
        return results[combine].sort_values('timestamp').reset_index(drop=True)

    # Suma wszystkich
    base = vals[0].set_index('timestamp')
    for ts in vals[1:]:
        base = base.add(ts.set_index('timestamp'), fill_value=0)
    return base.reset_index().sort_values('timestamp').reset_index(drop=True)


# ══════════════════════════════════════════════════════════════
#  GŁÓWNA FUNKCJA
# ══════════════════════════════════════════════════════════════

def convert_to_profile(
    file_paths,
    output_path=None,
    n_hours=8760,
    interactive=True,
    b_sections='ask',       # 'ask'|'all'|'first'|'second'
    f_combine='ask',        # 'ask'|'sum'|'first'|'second'
):
    """
    Konwertuje jeden lub wiele plików na profil n_hours godzinowy.

    Parametry
    ---------
    file_paths   : str lub list[str]
    output_path  : ścieżka wynikowa (auto jeśli None)
    n_hours      : domyślnie 8760 (1 rok)
    interactive  : True = zadaje pytania użytkownikowi
    b_sections   : wybór sekcji Power SCADA
    f_combine    : łączenie arkuszy TR1/TR2
    """
    if isinstance(file_paths, str):
        file_paths = [file_paths]

    print(f"\n{'='*62}")
    print(f"🔍  Analizuję {len(file_paths)} plik(ów)…")

    # ── 1. Wykrywanie formatów ──────────────────────────────
    by_fmt = {}           # fmt → [(path, sheet, df_full)]
    empty_files = []

    for path in file_paths:
        fname = os.path.basename(path)
        print(f"\n📄  {fname}")
        try:
            preview = _read_xlsx(path, nrows=20)
        except Exception as e:
            print(f"    ✗ Błąd odczytu: {e}")
            continue

        fmt_map = detect_format(preview)
        full_sheets = _read_xlsx(path)

        for sh, fmt in fmt_map.items():
            name = FORMAT_NAMES.get(fmt, '?')
            print(f"    [{sh}] → FORMAT {fmt}:  {name}")
            df_full = full_sheets.get(sh, pd.DataFrame())
            if fmt == '?':
                empty_files.append((path, sh, df_full))
            else:
                by_fmt.setdefault(fmt, []).append((path, sh, df_full))

    # ── 2. Obsługa nieznanych formatów ──────────────────────
    if empty_files and interactive:
        for path, sh, df in empty_files:
            fname = os.path.basename(path)
            if df is None or df.empty:
                print(f"\n⚠   {fname} [{sh}] – pusty arkusz, pomijam.")
                continue
            print(f"\n⚠   Nieznany format: {fname} [{sh}]")
            forced = _ask("Jak traktować?",
                         ['Pomiń', 'Tauron/OSD (A)', 'Power SCADA (B)',
                          'PROMET godzinowy (D)', 'PROMET 15-min (E)'])
            fmap = {'Tauron/OSD (A)':'A','Power SCADA (B)':'B',
                    'PROMET godzinowy (D)':'D','PROMET 15-min (E)':'E'}
            f2 = fmap.get(forced)
            if f2:
                by_fmt.setdefault(f2, []).append((path, sh, df))

    if not by_fmt:
        print("\n❌  Nie rozpoznano żadnego formatu.")
        return None

    # ── 3. Wybór sekcji Power SCADA (raz, przed pętlą) ──────
    sec_choice = b_sections
    if 'B' in by_fmt and sec_choice == 'ask' and interactive:
        path0, sh0, df0 = by_fmt['B'][0]
        secs0 = _b_sections(df0)
        if len(secs0) > 1:
            print(f"\n📊  {os.path.basename(path0)} ma {len(secs0)} sekcje:")
            for i, s in enumerate(secs0):
                print(f"    {i+1}. {s['name']}")
            ans = _ask("Które sekcje sumować jako 'consumption'?",
                       ['Wszystkie (suma)', 'Tylko pierwsza', 'Tylko druga'])
            sec_choice = {'Wszystkie (suma)':'all',
                          'Tylko pierwsza':'first',
                          'Tylko druga':'second'}[ans]
        else:
            sec_choice = 'all'
    elif sec_choice == 'ask':
        sec_choice = 'all'

    # ── 4. Wybór łączenia arkuszy F ──────────────────────────
    fc_choice = f_combine
    if 'F' in by_fmt and fc_choice == 'ask' and interactive:
        path_f   = by_fmt['F'][0][0]
        sheets_f = _read_xlsx(path_f)
        f_sheets = [s for s, df in sheets_f.items()
                    if df is not None and 'Moce godzinowe' in _txt(df)]
        if len(f_sheets) > 1:
            ans = _ask(f"Arkusze: {f_sheets}. Jak połączyć?",
                       ['Zsumuj wszystkie (łączna moc)',
                        f'Tylko {f_sheets[0]}',
                        f'Tylko {f_sheets[1]}'])
            fc_choice = 'sum' if 'Zsumuj' in ans else \
                        f_sheets[0] if f_sheets[0] in ans else f_sheets[1]
        else:
            fc_choice = 'sum'
    elif fc_choice == 'ask':
        fc_choice = 'sum'

    # ── 5. Parsowanie ────────────────────────────────────────
    all_ts = []

    # FORMAT A
    for path, sh, df in by_fmt.get('A', []):
        print(f"\n▶  [A] {os.path.basename(path)}")
        try:
            ts = parse_A(df)
            print(f"    {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
            all_ts.append(ts)
        except Exception as e:
            print(f"    ✗ {e}")

    # FORMAT B
    if 'B' in by_fmt:
        b_paths = list(dict.fromkeys(p for p, s, d in by_fmt['B']))
        if len(b_paths) > 1:
            print(f"\n▶  [B] Scalanie {len(b_paths)} plików Power SCADA  (sekcje: {sec_choice})")
            try:
                ts = merge_B(b_paths, sections=sec_choice)
                all_ts.append(ts)
            except Exception as e:
                print(f"    ✗ {e}")
        else:
            path, sh, df = by_fmt['B'][0]
            print(f"\n▶  [B] {os.path.basename(path)}")
            try:
                ts = parse_B(df, sections=sec_choice)
                print(f"    {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
                all_ts.append(ts)
            except Exception as e:
                print(f"    ✗ {e}")

    # FORMAT C
    for path, sh, df in by_fmt.get('C', []):
        print(f"\n▶  [C] {os.path.basename(path)}")
        try:
            ts = parse_C(df)
            print(f"    {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
            all_ts.append(ts)
        except Exception as e:
            print(f"    ✗ {e}")

    # FORMAT D / E
    for fmt in ('D', 'E'):
        seen = set()
        for path, sh, df in by_fmt.get(fmt, []):
            if path in seen:
                continue
            seen.add(path)
            print(f"\n▶  [{fmt}] {os.path.basename(path)}")
            try:
                ts = parse_DE(df)
                print(f"    {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
                all_ts.append(ts)
            except Exception as e:
                print(f"    ✗ {e}")

    # FORMAT F
    if 'F' in by_fmt:
        path_f = by_fmt['F'][0][0]
        print(f"\n▶  [F] {os.path.basename(path_f)}")
        try:
            ts = parse_F(_read_xlsx(path_f), combine=fc_choice)
            print(f"    {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
            all_ts.append(ts)
        except Exception as e:
            print(f"    ✗ {e}")

    if not all_ts:
        print("\n❌  Brak wyekstrahowanych danych.")
        return None

    # ── 6. Łączenie strumieni ────────────────────────────────
    if len(all_ts) > 1:
        print(f"\n📊  {len(all_ts)} strumienie danych:")
        for i, ts in enumerate(all_ts):
            print(f"    {i+1}. {ts.timestamp.min().date()} → "
                  f"{ts.timestamp.max().date()} ({len(ts)}h)")
        if interactive:
            ans = _ask("Co zrobić z wieloma strumieniami?",
                       ['Zsumuj wszystkie', 'Użyj tylko pierwszego',
                        'Użyj tylko drugiego'])
        else:
            ans = 'Zsumuj wszystkie'

        if 'pierwszego' in ans:
            combined = all_ts[0]
        elif 'drugiego' in ans:
            combined = all_ts[1]
        else:
            base = all_ts[0].set_index('timestamp')
            for ts in all_ts[1:]:
                base = base.add(ts.set_index('timestamp'), fill_value=0)
            combined = base.reset_index()
    else:
        combined = all_ts[0]

    # ── 7. Okno 8760h + zapis ────────────────────────────────
    profile = _window_8760(combined, n=n_hours)

    if output_path is None:
        base = os.path.splitext(os.path.basename(file_paths[0]))[0]
        output_path = f'/mnt/user-data/outputs/profil_{base}_{n_hours}h.xlsx'

    _save_profile(profile, output_path)
    return profile


# ══════════════════════════════════════════════════════════════
#  CLI
# ══════════════════════════════════════════════════════════════

if __name__ == '__main__':
    import argparse
    p = argparse.ArgumentParser(
        description='Konwertuj dane energetyczne na profil 8760h')
    p.add_argument('files', nargs='+', help='Pliki wejściowe (.xlsx/.xls)')
    p.add_argument('-o', '--output',   help='Plik wyjściowy')
    p.add_argument('-n', '--hours',    type=int, default=8760)
    p.add_argument('--auto',           action='store_true',
                   help='Tryb automatyczny (bez pytań)')
    p.add_argument('--sections',       default='ask',
                   choices=['ask','all','first','second'],
                   help='Wybór sekcji Power SCADA')
    p.add_argument('--combine',        default='ask',
                   choices=['ask','sum','first','second'],
                   help='Łączenie arkuszy TR1/TR2')
    args = p.parse_args()
    convert_to_profile(
        args.files,
        output_path=args.output,
        n_hours=args.hours,
        interactive=not args.auto,
        b_sections=args.sections,
        f_combine=args.combine,
    )
