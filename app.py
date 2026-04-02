"""
Konwerter Profili Energii
Aplikacja Streamlit — lokalnie lub Streamlit Cloud
"""

import streamlit as st
import pandas as pd
import numpy as np
import os, re, io, tempfile, warnings, zipfile
from pathlib import Path

warnings.filterwarnings('ignore')

# ── Import parsera ──────────────────────────────────────────
from profil_converter import (
    _read_xlsx, detect_format, FORMAT_NAMES,
    parse_A, parse_B, parse_C, parse_DE, parse_F,
    merge_B, _b_sections, _window_8760, _save_profile,
)

# ══════════════════════════════════════════════════════════
#  KONFIGURACJA STRONY
# ══════════════════════════════════════════════════════════

st.set_page_config(
    page_title="Konwerter Profili Energii",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ── Style ──────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600&display=swap');

html, body, [class*="css"] {
    font-family: 'IBM Plex Sans', sans-serif;
}

/* Ciemne tło główne */
.stApp {
    background-color: #0d1117;
    color: #e6edf3;
}

/* Nagłówki */
h1, h2, h3 { font-family: 'IBM Plex Mono', monospace; color: #58a6ff; }
h1 { font-size: 2rem !important; letter-spacing: -0.5px; }
h3 { font-size: 1.1rem !important; color: #79c0ff; }

/* Karty formatów */
.fmt-card {
    background: #161b22;
    border: 1px solid #30363d;
    border-radius: 8px;
    padding: 12px 16px;
    margin: 6px 0;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.85rem;
}
.fmt-card .badge {
    display: inline-block;
    background: #1f6feb;
    color: #fff;
    border-radius: 4px;
    padding: 2px 8px;
    font-size: 0.75rem;
    font-weight: 600;
    margin-right: 8px;
}
.fmt-card .badge-ok   { background: #2ea44f; }
.fmt-card .badge-warn { background: #d29922; }
.fmt-card .badge-err  { background: #da3633; }

/* Wynik */
.result-box {
    background: #0d2818;
    border: 1px solid #2ea44f;
    border-radius: 8px;
    padding: 16px 20px;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.85rem;
    margin-top: 12px;
}

/* Separator */
hr { border-color: #21262d; }

/* Streamlit overrides */
.stDownloadButton > button {
    background: #238636 !important;
    color: white !important;
    border: none !important;
    font-family: 'IBM Plex Mono', monospace !important;
    font-weight: 600 !important;
    padding: 10px 24px !important;
    border-radius: 6px !important;
    font-size: 0.9rem !important;
}
.stDownloadButton > button:hover { background: #2ea44f !important; }

.stSelectbox label, .stRadio label { color: #8b949e; font-size: 0.85rem; }

div[data-testid="stFileUploaderDropzone"] {
    background: #161b22 !important;
    border: 2px dashed #30363d !important;
    border-radius: 8px !important;
}
div[data-testid="stFileUploaderDropzone"]:hover {
    border-color: #58a6ff !important;
}

.stAlert { border-radius: 8px; }
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════
#  HELPERY
# ══════════════════════════════════════════════════════════

def save_uploaded(uploaded_files) -> list[str]:
    """Zapisuje przesłane pliki do katalogu tymczasowego, zwraca ścieżki."""
    tmpdir = tempfile.mkdtemp()
    paths  = []
    for uf in uploaded_files:
        dst = os.path.join(tmpdir, uf.name)
        with open(dst, 'wb') as f:
            f.write(uf.getvalue())
        paths.append(dst)
    return paths


def df_to_xlsx_bytes(profile: pd.DataFrame) -> bytes:
    """Serializuje profil do bajtów XLSX."""
    buf = io.BytesIO()
    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        tmppath = tmp.name
    _save_profile(profile, tmppath)
    with open(tmppath, 'rb') as f:
        buf.write(f.read())
    os.unlink(tmppath)
    return buf.getvalue()


def fmt_badge(code: str) -> str:
    cls = 'badge-ok' if code not in ('?','') else 'badge-warn'
    name = FORMAT_NAMES.get(code, 'Nieznany')
    return f'<span class="badge {cls}">{code}</span>{name}'


def analyse_files(paths: list[str]) -> dict:
    """
    Zwraca słownik z informacjami o każdym pliku.
    {path: {sheets: {sh: fmt}, has_B, has_F, ...}}
    """
    info = {}
    for path in paths:
        try:
            preview = _read_xlsx(path, nrows=20)
            fmts    = detect_format(preview)
        except Exception as e:
            fmts = {'?': '?'}
        info[path] = {
            'name':   os.path.basename(path),
            'fmts':   fmts,
            'has_B':  'B' in fmts.values(),
            'has_F':  'F' in fmts.values(),
            'error':  None,
        }
    return info


# ══════════════════════════════════════════════════════════
#  GŁÓWNY INTERFEJS
# ══════════════════════════════════════════════════════════

# ── Nagłówek ────────────────────────────────────────────
st.markdown("# ⚡ Konwerter Profili Energii")
st.markdown(
    "<p style='color:#8b949e;font-size:0.9rem;margin-top:-8px'>"
    "Wgraj pliki z danymi energetycznymi → automatyczne wykrywanie formatu → profil 8760h</p>",
    unsafe_allow_html=True,
)
st.markdown("---")

# ── Upload ───────────────────────────────────────────────
col_up, col_info = st.columns([2, 1])

with col_up:
    st.markdown("### 📂 Pliki wejściowe")
    uploaded = st.file_uploader(
        "Wgraj jeden lub więcej plików (.xlsx, .xls)",
        type=['xlsx', 'xls'],
        accept_multiple_files=True,
        label_visibility="collapsed",
    )

with col_info:
    st.markdown("### ℹ️ Obsługiwane formaty")
    for code, name in FORMAT_NAMES.items():
        if code == '?':
            continue
        st.markdown(
            f'<div class="fmt-card"><span class="badge">{code}</span>{name}</div>',
            unsafe_allow_html=True,
        )

if not uploaded:
    st.markdown(
        "<div style='text-align:center;padding:60px;color:#484f58;font-size:1rem;'>"
        "⬆️ Wgraj pliki aby zacząć</div>",
        unsafe_allow_html=True,
    )
    st.stop()

# ── Zapis do katalogu tymczasowego ──────────────────────
paths   = save_uploaded(uploaded)
info    = analyse_files(paths)

# ── Wyświetlenie wykrytych formatów ─────────────────────
st.markdown("---")
st.markdown("### 🔍 Wykryte formaty")

all_fmts = set()
for data in info.values():
    all_fmts.update(data['fmts'].values())

unknowns = [p for p, d in info.items() if '?' in d['fmts'].values()]

cols = st.columns(min(len(paths), 3))
for idx, (path, data) in enumerate(info.items()):
    with cols[idx % len(cols)]:
        sheets_html = ''.join(
            f'<div class="fmt-card">'
            f'<b style="color:#8b949e;font-size:0.75rem">{sh}</b><br>'
            f'{fmt_badge(fmt)}'
            f'</div>'
            for sh, fmt in data['fmts'].items()
        )
        st.markdown(
            f'<div style="background:#161b22;border:1px solid #30363d;'
            f'border-radius:8px;padding:12px 14px;margin-bottom:8px">'
            f'<b style="font-size:0.9rem">📄 {data["name"]}</b>'
            f'{sheets_html}</div>',
            unsafe_allow_html=True,
        )

# ── Pytania konfiguracyjne ──────────────────────────────
st.markdown("---")
st.markdown("### ⚙️ Konfiguracja")

config = {}

# Nieznane formaty
if unknowns:
    st.warning(f"⚠️ {len(unknowns)} plik(ów) ma nieznany format. Wskaż jak je traktować:")
    for path in unknowns:
        fname = os.path.basename(path)
        choice = st.radio(
            f"`{fname}`",
            ['Pomiń', 'Tauron/OSD (A)', 'Power SCADA (B)',
             'PROMET godzinowy (D)', 'PROMET 15-min (E)'],
            horizontal=True, key=f'unk_{fname}',
        )
        config[f'unk_{path}'] = choice

# Sekcje Power SCADA
has_B = any(d['has_B'] for d in info.values())
if has_B:
    # Podgląd sekcji z pierwszego pliku B
    b_path = next(p for p, d in info.items() if d['has_B'])
    try:
        raw_b  = _read_xlsx(b_path)
        df_b   = list(raw_b.values())[0]
        secs_b = _b_sections(df_b)
        sec_names = [s['name'] for s in secs_b]
    except:
        sec_names = ['Sekcja 1', 'Sekcja 2']

    if len(sec_names) > 1:
        st.markdown(f"**Power SCADA** — wykryto {len(sec_names)} sekcje: "
                    f"`{'`, `'.join(sec_names)}`")
        sec_choice = st.radio(
            "Które sekcje uwzględnić jako zużycie?",
            ['Wszystkie (suma)', 'Tylko pierwsza', 'Tylko druga'],
            horizontal=True, key='b_sections',
        )
        config['b_sections'] = {
            'Wszystkie (suma)': 'all',
            'Tylko pierwsza':   'first',
            'Tylko druga':      'second',
        }[sec_choice]
    else:
        config['b_sections'] = 'all'
else:
    config['b_sections'] = 'all'

# TR1/TR2
has_F = any(d['has_F'] for d in info.values())
if has_F:
    f_path   = next(p for p, d in info.items() if d['has_F'])
    f_sheets = list(_read_xlsx(f_path).keys())
    if len(f_sheets) > 1:
        st.markdown(f"**moce_godzinowe** — arkusze: `{'`, `'.join(f_sheets)}`")
        f_choice = st.radio(
            "Jak połączyć arkusze?",
            ['Zsumuj wszystkie', f'Tylko {f_sheets[0]}', f'Tylko {f_sheets[1]}'],
            horizontal=True, key='f_combine',
        )
        config['f_combine'] = 'sum' if 'Zsumuj' in f_choice else \
                              f_sheets[0] if f_sheets[0] in f_choice else f_sheets[1]
    else:
        config['f_combine'] = 'sum'
else:
    config['f_combine'] = 'sum'

# Wiele strumieni
col1, col2 = st.columns(2)
with col1:
    config['n_hours'] = st.number_input(
        "Liczba godzin w profilu",
        min_value=24, max_value=17520, value=8760, step=24,
    )
with col2:
    config['multi_streams'] = st.radio(
        "Jeśli jest kilka strumieni danych:",
        ['Zsumuj wszystkie', 'Użyj tylko pierwszego'],
        horizontal=True, key='multi',
    )

# ── Przycisk ────────────────────────────────────────────
st.markdown("---")
run_btn = st.button("▶  Generuj profil", type="primary", use_container_width=True)

# ══════════════════════════════════════════════════════════
#  PRZETWARZANIE
# ══════════════════════════════════════════════════════════

if run_btn:
    progress = st.progress(0, text="Inicjalizacja…")
    log_area = st.empty()
    logs     = []

    def log(msg):
        logs.append(msg)
        log_area.markdown(
            '<div style="background:#161b22;border:1px solid #30363d;'
            'border-radius:6px;padding:10px 14px;font-family:IBM Plex Mono,'
            'monospace;font-size:0.8rem;color:#8b949e;max-height:220px;'
            'overflow-y:auto">' +
            '<br>'.join(logs[-20:]) +
            '</div>',
            unsafe_allow_html=True,
        )

    try:
        all_ts   = []
        by_fmt   = {}
        n_files  = len(paths)

        # ── Zbierz dane wg formatu ────────────────────────
        for i, (path, data) in enumerate(info.items()):
            progress.progress((i+1) / (n_files * 2), text=f"Analizuję {data['name']}…")
            full_sheets = _read_xlsx(path)

            for sh, fmt in data['fmts'].items():
                # Obsługa nieznanych
                if fmt == '?':
                    override = config.get(f'unk_{path}', 'Pomiń')
                    fmap = {'Tauron/OSD (A)':'A','Power SCADA (B)':'B',
                            'PROMET godzinowy (D)':'D','PROMET 15-min (E)':'E'}
                    fmt = fmap.get(override, '?')
                    if fmt == '?':
                        log(f"⏭  Pomijam {data['name']} [{sh}]")
                        continue

                df_full = full_sheets.get(sh, pd.DataFrame())
                if fmt not in ('?', ''):
                    by_fmt.setdefault(fmt, []).append((path, sh, df_full))

        # ── Parsuj ──────────────────────────────────────
        sec_choice = config.get('b_sections', 'all')
        fc_choice  = config.get('f_combine',  'sum')

        # FORMAT A
        for path, sh, df in by_fmt.get('A', []):
            log(f"[A] {os.path.basename(path)} …")
            ts = parse_A(df)
            log(f"    ✓ {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
            all_ts.append(ts)

        # FORMAT B
        if 'B' in by_fmt:
            b_paths = list(dict.fromkeys(p for p, s, d in by_fmt['B']))
            if len(b_paths) > 1:
                log(f"[B] Scalanie {len(b_paths)} plików Power SCADA…")
                ts = merge_B(b_paths, sections=sec_choice)
                log(f"    ✓ {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
            else:
                path, sh, df = by_fmt['B'][0]
                log(f"[B] {os.path.basename(path)} …")
                ts = parse_B(df, sections=sec_choice)
                log(f"    ✓ {len(ts)}h")
            all_ts.append(ts)

        # FORMAT C
        for path, sh, df in by_fmt.get('C', []):
            log(f"[C] {os.path.basename(path)} …")
            ts = parse_C(df)
            log(f"    ✓ {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
            all_ts.append(ts)

        # FORMAT D/E
        for fmt in ('D', 'E'):
            seen = set()
            for path, sh, df in by_fmt.get(fmt, []):
                if path in seen:
                    continue
                seen.add(path)
                log(f"[{fmt}] {os.path.basename(path)} …")
                ts = parse_DE(df)
                log(f"    ✓ {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
                all_ts.append(ts)

        # FORMAT F
        if 'F' in by_fmt:
            path_f = by_fmt['F'][0][0]
            log(f"[F] {os.path.basename(path_f)} …")
            ts = parse_F(_read_xlsx(path_f), combine=fc_choice)
            log(f"    ✓ {len(ts)}h  {ts.timestamp.min().date()} → {ts.timestamp.max().date()}")
            all_ts.append(ts)

        if not all_ts:
            st.error("❌ Brak wyekstrahowanych danych.")
            st.stop()

        # ── Łączenie strumieni ───────────────────────────
        progress.progress(0.85, text="Łączę strumienie…")
        if len(all_ts) > 1:
            if config['multi_streams'] == 'Użyj tylko pierwszego':
                combined = all_ts[0]
            else:
                base = all_ts[0].set_index('timestamp')
                for ts in all_ts[1:]:
                    base = base.add(ts.set_index('timestamp'), fill_value=0)
                combined = base.reset_index()
        else:
            combined = all_ts[0]

        # ── Okno 8760h ──────────────────────────────────
        progress.progress(0.95, text="Buduję profil…")
        n = int(config['n_hours'])
        profile = _window_8760(combined, n=n)

        log(f"\n🏁 Profil gotowy: {len(profile)}h")
        log(f"   {profile.timestamp.iloc[0].strftime('%Y-%m-%d')} → "
            f"{profile.timestamp.iloc[-1].strftime('%Y-%m-%d')}")
        log(f"   Consumption: {profile.consumption.sum():,.0f} kWh")
        log(f"   Production : {profile.get('production', pd.Series([0])).sum():,.0f} kWh")

        progress.progress(1.0, text="Gotowe ✓")

        # ── Podgląd danych ──────────────────────────────
        st.markdown("---")
        st.markdown("### ✅ Wynik")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Godziny",     f"{len(profile):,}")
        m2.metric("Od",          profile.timestamp.iloc[0].strftime('%Y-%m-%d'))
        m3.metric("Do",          profile.timestamp.iloc[-1].strftime('%Y-%m-%d'))
        m4.metric("Consumption", f"{profile.consumption.sum()/1e3:,.1f} MWh")

        with st.expander("Podgląd pierwszych 48h"):
            st.dataframe(
                profile.head(48).style.format({
                    'consumption': '{:.3f}',
                    'production':  '{:.3f}',
                }),
                use_container_width=True,
            )

        # ── Wykres ──────────────────────────────────────
        chart_data = profile.set_index('timestamp')[['consumption']].copy()
        # Resample do dobowych dla czytelności
        chart_daily = chart_data.resample('D').sum()
        st.line_chart(chart_daily, color=['#58a6ff'])

        # ── Pobieranie ──────────────────────────────────
        xlsx_bytes = df_to_xlsx_bytes(profile)
        out_name   = f"profil_{profile.timestamp.iloc[0].strftime('%Y%m%d')}_" \
                     f"{profile.timestamp.iloc[-1].strftime('%Y%m%d')}_{n}h.xlsx"

        st.download_button(
            label=f"⬇  Pobierz {out_name}",
            data=xlsx_bytes,
            file_name=out_name,
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            use_container_width=True,
        )

    except Exception as e:
        st.error(f"❌ Błąd: {e}")
        import traceback
        st.code(traceback.format_exc())

# ── Stopka ──────────────────────────────────────────────
st.markdown("---")
st.markdown(
    "<p style='color:#484f58;font-size:0.75rem;text-align:center'>"
    "Konwerter Profili Energii • Formaty: A B C D E F</p>",
    unsafe_allow_html=True,
)
