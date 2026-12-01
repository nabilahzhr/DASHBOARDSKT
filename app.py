"""
Dashboard Monitoring Kualitas Produksi Rokok SKT - PT. XYZ
Six Sigma (DMAI): Define - Measure - Analyze - Improve
Tema visual: Warm Stone, Midnight Navy, Champagne Gold (latar batu hangat terang, navy untuk sidebar/aksen, emas sebagai sorotan).

Prinsip visualisasi mengikuti Cole Nussbaumer Knaflic, "Storytelling with Data":
  1. Pilih visual yang tepat (bar horizontal terurut, garis untuk tren; tanpa pie/donut, tanpa sumbu ganda).
  2. Buang clutter (tanpa gridline, tanpa bingkai, tanpa legenda: label langsung pada data).
  3. Fokuskan perhatian (netral gelap sebagai dasar, satu warna aksen champagne gold; tanpa merah/hijau).
  4. Judul berupa pesan/kesimpulan, subjudul menjelaskan apa yang ditampilkan.
"""
import io
import os
import html as _html
import re
import json
import tempfile
from pathlib import Path
from datetime import date
from statistics import NormalDist

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

# ============================================================
# KONFIGURASI & PALET WARNA (Warm Stone · Midnight Navy · Champagne Gold)
# ============================================================
st.set_page_config(page_title="Dashboard kualitas SKT", page_icon="📊", layout="wide",
                   initial_sidebar_state="expanded")

BG = "#E8E3D9"          # latar aplikasi: warm stone (terang)
NAVY = "#142036"        # midnight navy: sidebar, header, kartu kesimpulan (bukan latar utama)
CARD = "#FBF9F4"        # putih hangat: kartu, panel grafik, tabel
CARD_2 = "#F3EFE6"      # permukaan sekunder (header tabel, pita level sigma)
LINE = "#D2CABB"        # border tipis (batu hangat)
GOLD = "#C6A46A"        # champagne gold: aksen (border, ikon, indikator aktif, isi batang sorotan)
GOLD_LIGHT = "#E3CFA3"  # gold terang: teks tebal di atas navy
BURGUNDY = "#6B1F2E"     # burgundy: cabang utama & label kategori diagram fishbone
GOLD_DEEP = "#7A5F2E"   # gold tua: hanya untuk teks/garis tipis di atas latar terang (kontras terbaca)
INK = "#343A40"         # charcoal: teks utama
GRAY_DARK = "#4B525A"   # teks sekunder
GRAY = "#5E6670"        # label pendukung
GRAY_LIGHT = "#9FA8B8"  # batang non-sorotan, garis batas, sumbu
H_STD, H_COMPACT = 440, 300   # tinggi grafik seragam: standar & ringkas
DISPLAY_FONT = "Poppins, Segoe UI, Helvetica Neue, Arial, sans-serif"
BODY_FONT = "Poppins, Segoe UI, Helvetica Neue, Arial, sans-serif"

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700&display=swap');

:root { --radius: 12px; --shadow: 0 1px 2px rgba(27,41,64,.05), 0 14px 30px -20px rgba(27,41,64,.38); }
html, body, .stApp, .stMarkdown, .stMarkdown p, .stMarkdown li, label, button, input, textarea,
[data-testid="stMetric"], [data-testid="stCaptionContainer"], [data-baseweb="tab"] { font-family: %BODY%; }
.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], section.main { background: %BG% !important; color: %INK%; }
.stApp p, .stApp li, .stApp label { color: %INK%; }
[data-testid="stHeader"] { background: transparent; }
footer { visibility: hidden; }
.block-container { padding-top: 2rem; padding-bottom: 3rem; max-width: 1400px; }
hr { border-color: %LINE% !important; }
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { color: %GRAY% !important; }
::selection { background: rgba(198,164,106,.38); color: %INK%; }
*:focus-visible { outline: 2px solid %GOLD% !important; outline-offset: 2px; }
* { scrollbar-width: thin; scrollbar-color: #C4BBA8 transparent; }

/* ---------- tipografi ---------- */
h1, h2, h3 { font-family: %DISPLAY%; color: %INK%; letter-spacing: .2px; }
.stApp h4 { font-family: %BODY%; color: %GOLD_DEEP%; font-size: .78rem; font-weight: 700; letter-spacing: 1.8px;
            margin-top: 1.6rem; margin-bottom: .6rem; }

/* ---------- KPI ---------- */
div[data-testid="stMetric"] { background: %CARD%; border: 1px solid %LINE%; padding: 10px 14px; border-radius: var(--radius);
                              min-height: 0; box-shadow: inset 0 3px 0 %GOLD%, var(--shadow); }
[data-testid="stMetricLabel"], [data-testid="stMetricLabel"] * { color: %GRAY_DARK% !important; font-size: .68rem;
                              font-weight: 600; letter-spacing: 1.1px; }
[data-testid="stMetricValue"], [data-testid="stMetricValue"] * { color: %NAVY% !important; font-family: %BODY%; font-weight: 600;
                              font-size: 1.45rem; line-height: 1.25; font-variant-numeric: tabular-nums; }

/* ---------- bingkai grafik, tabel, panel ---------- */
div[data-testid="stPlotlyChart"] { background: %CARD%; border: 1px solid %LINE%; border-radius: var(--radius);
                                   padding: 4px 18px 6px 18px; overflow: hidden; margin-bottom: 8px; box-shadow: var(--shadow); }
div[data-testid="stDataFrame"] { background: %CARD%; border: 1px solid %LINE%; border-radius: 4px; overflow: hidden;
                                 box-shadow: none; }
.tbl-wrap { background: %CARD%; border: 1px solid %LINE%; border-radius: 4px; overflow: auto; margin: 2px 0 8px 0; }
.tbl { width: 100%; border-collapse: collapse; font-family: %BODY%; font-size: 13.5px; color: %INK%; line-height: 1.4; }
.tbl thead th { position: sticky; top: 0; z-index: 1; background: %NAVY%; color: %CARD%; font-weight: 600; font-size: 12.5px;
                text-align: left; padding: 10px 14px; white-space: nowrap; border-bottom: 1px solid %NAVY%; }
.tbl td { padding: 8px 14px; border-bottom: 1px solid %LINE%; vertical-align: top; }
.tbl tbody tr:last-child td { border-bottom: 0; }
.tbl tbody tr:hover td { background: %CARD_2%; }
.tbl th.n, .tbl td.n { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
[data-testid="stExpander"] details { background: %CARD%; border: 1px solid %LINE%; border-radius: var(--radius); box-shadow: var(--shadow); }
[data-testid="stExpander"] summary, [data-testid="stExpander"] summary p { color: %INK%; font-weight: 500; }
[class*="st-key-panel-"] { background: %CARD%; border: 1px solid %LINE%; border-radius: var(--radius);
    padding: 18px 20px 20px 20px; box-shadow: var(--shadow); margin-bottom: 8px; }
[class*="st-key-panel-"] div[data-testid="stDataFrame"] { background: transparent; }
.panel-h { border-bottom: 1px solid %LINE%; padding-bottom: 12px; margin-bottom: 14px; }
.panel-h .t { font-family: %DISPLAY%; font-weight: 600; font-size: 18px; color: %INK%; line-height: 1.3; }
.panel-h .s { color: %GRAY_DARK%; font-size: 13px; margin-top: 3px; }

/* ---------- header halaman ---------- */
.hero { background: linear-gradient(120deg, %NAVY% 0%, #1E2E4B 100%); border: 1px solid rgba(198,164,106,.45);
        border-radius: 14px; padding: 26px 32px 28px 32px; margin-bottom: 22px; position: relative; overflow: hidden;
        box-shadow: var(--shadow); }
.hero::after { content: ""; position: absolute; left: 0; right: 0; bottom: 0; height: 3px;
               background: linear-gradient(90deg, %GOLD% 0%, rgba(198,164,106,0) 75%); }
.hero .eyebrow { color: %GOLD%; font-size: 11.5px; letter-spacing: 3px; font-weight: 600; }
.hero .title { font-family: %DISPLAY%; color: %CARD%; font-size: 26px; font-weight: 600; margin: 8px 0 4px 0; line-height: 1.3; text-transform: uppercase; letter-spacing: .5px; }
.hero .sub { color: rgba(251,249,244,.78); font-size: 14px; letter-spacing: .3px; }
.page-h { display: flex; align-items: baseline; gap: 14px; flex-wrap: wrap; margin: 4px 0 6px 0; }
.page-h .stage { color: %NAVY%; background: %GOLD%; font-weight: 700; font-size: 11px; letter-spacing: 1.6px;
    padding: 4px 10px; border-radius: 999px; }
.page-h .name { font-family: %DISPLAY%; font-weight: 600; font-size: 1.6rem; color: %INK%; line-height: 1.25; }
.page-rule { height: 1px; background: linear-gradient(90deg, %GOLD% 0%, rgba(198,164,106,0) 100%); margin: 10px 0 18px 0; }

/* ---------- kartu kustom ---------- */
.card { background: %CARD%; border: 1px solid %LINE%; border-radius: var(--radius); padding: 18px 20px; height: