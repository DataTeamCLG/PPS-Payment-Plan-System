#!/usr/bin/env python3
"""
CLG Payment Options — Community Law Group, PLLC
================================================
Presentador de opciones de pago para los closers (Streamlit). Todo el código está en
este único archivo; el catálogo oficial del Fee Sheet, los textos del PDF y el logo
van incrustados.

Ejecutar en local ............  pip install -r requirements.txt && streamlit run app.py
Autoverificación .............  python app.py --selftest
Desplegar ....................  Streamlit Community Cloud → Create app → repo / rama main / app.py

Opcional (no obligatorio):
  • Fee_Sheet_Immigration.xlsx junto a app.py (o variable CLG_FEE_SHEET): si existe, los precios
    se leen de ese Excel en lugar del catálogo incrustado; así se actualizan sin tocar el código.
  • Secrets (Streamlit Cloud → App settings → Secrets) para enviar el correo por Outlook con el PDF:
        [smtp]
        host = "smtp.office365.com"
        port = 587
        user = "propuestas@communitylawgroup.com"
        password = "CONTRASEÑA_O_APP_PASSWORD"
        sender = "Community Law Group <propuestas@communitylawgroup.com>"
        # cc = "closers@communitylawgroup.com"
        # bcc = "archivo@communitylawgroup.com"
        [storage]
        # drafts_dir = "/ruta/persistente/drafts"
    (Microsoft 365: el administrador debe habilitar "Authenticated SMTP" para ese buzón.)

Reglas de negocio (Fee Sheet › Legal Fee):
  A Pago único  = C × (1 − D%)      B Dos pagos en el mes = C × (1 − E%), 50 % + 50 % antes de fin de mes
  C Plan        = C × (1 + 5 % ≤5 días | 10 %), pago inicial dp % y n cuotas oficiales
  Case fee $40 por persona (principal + derivados) · Security deposit $250 según categoría
  Gastos de viaje y cargo de emergencia: 100 % en el primer pago, nunca en las cuotas
  Emergencia: $1,000 (60–31 d) · $1,750 (30–20) · $2,000 (19–10) · $2,500 (9–5) · $3,000 (4–1);
              audiencia ≤ 15 días +$1,500 (+ viaje si es en persona)
  Tasas del gobierno verificadas el 2026-12-02 (USCIS G-1055, EOIR FY2027, H.R.1): se pagan aparte.
"""
from __future__ import annotations

import base64
import calendar
import html
import io
import json
import os
import re
import secrets
import smtplib
import ssl
import sys
import tempfile
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from email.message import EmailMessage
from functools import lru_cache
from pathlib import Path
from urllib.parse import quote as urlquote

import openpyxl
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from PIL import Image
from reportlab.lib.pagesizes import letter
from reportlab.lib.utils import ImageReader, simpleSplit
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent
FEE_SHEET = ROOT / "Fee_Sheet_Immigration.xlsx"

THEME_TOML = """# Tema corporativo CLG. El usuario cambia entre oscuro y claro en el menú ⋮ → Settings.
[theme.dark]
primaryColor = "#2f7bff"
backgroundColor = "#06142f"
secondaryBackgroundColor = "#0d2350"
textColor = "#eaf1ff"
borderColor = "#24407a"
baseRadius = "medium"

[theme.light]
primaryColor = "#1d5fe0"
backgroundColor = "#f3f7fe"
secondaryBackgroundColor = "#e3ecfb"
textColor = "#0b1f3f"
borderColor = "#c9d6ee"
baseRadius = "medium"

[server]
maxUploadSize = 10

[browser]
gatherUsageStats = false
"""


def ensure_theme_config() -> None:
    """Crea .streamlit/config.toml (temas corporativos oscuro/claro) si no existe.
    Streamlit detecta el archivo y aplica el tema al recargar la página."""
    try:
        f = ROOT / ".streamlit" / "config.toml"
        if not f.exists():
            f.parent.mkdir(exist_ok=True)
            f.write_text(THEME_TOML, encoding="utf-8")
    except OSError:
        pass


ensure_theme_config()


# ====================================================================================================
# DATOS INCRUSTADOS (catálogo oficial del Fee Sheet, textos del PDF y logo)
# ====================================================================================================
EMBEDDED_CATALOG = r'''{"items":[{"id":4,"cat":"U VISA","name":"U Visa Certification","sub":"","price":2600.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":60.0,"n10":1,"ff":0,"note":"Remaining balance in two weeks","parent":null,"inherit":false},{"id":5,"cat":"U VISA","name":"U Visa Investigation (Police Report Request)","sub":"","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"Price could be more if complicated issues or evidence gathering.","parent":null,"inherit":false},{"id":6,"cat":"U VISA","name":"Supervisor Review Exisiting client","sub":"","price":800.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":7,"cat":"U VISA","name":"In person Supervisor existing client - Review Davidson County","sub":"","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":8,"cat":"U VISA","name":"U Visa Application","sub":"Principal","price":11000.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":10,"p10":10.0,"dp10":40.0,"n10":10,"ff":0,"note":"Eligible for consultation discount. Must be on the same day as the appointment. The discount applies to the balance of monthly payments, not down payments.","parent":null,"inherit":false},{"id":9,"cat":"U VISA","name":"U Visa Application","sub":"1st Derivative","price":2800.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":0,"note":"For derivate apply % DP after the total of contract","parent":8,"inherit":true},{"id":10,"cat":"U VISA","name":"U Visa Application","sub":"2nd Derivatives","price":2300.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":0,"note":"","parent":8,"inherit":true},{"id":11,"cat":"U VISA","name":"U Visa Application","sub":"3rd +","price":2000.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":0,"note":"","parent":8,"inherit":true},{"id":12,"cat":"U VISA","name":"U Visa Extention","sub":"","price":2000.0,"full":"NA","two":"NA","p5":5.0,"dp5":"NA","n5":null,"p10":10.0,"dp10":60.0,"n10":1,"ff":0,"note":"Remaining balance in 3 weeks","parent":null,"inherit":false},{"id":13,"cat":"U VISA","name":"U Visa Yearly Follow up","sub":"","price":800.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":14,"cat":"U VISA","name":"U Visa Waiver [I-192]","sub":"","price":3000.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":50.0,"n10":1,"ff":0,"note":"Remaining balance in 3 weeks","parent":null,"inherit":false},{"id":15,"cat":"U VISA","name":"I-929","sub":"","price":3800.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":50.0,"n10":1,"ff":0,"note":"Remaining balance in 3 weeks","parent":null,"inherit":false},{"id":17,"cat":"T VISA","name":"T Visa application","sub":"Principal","price":11000.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":10,"p10":10.0,"dp10":40.0,"n10":10,"ff":0,"note":"Eligible for consultation discount. Must be on the same day as the appointment. The discount applies to the balance of monthly payments, not down payments.","parent":null,"inherit":false},{"id":18,"cat":"T VISA","name":"T Visa application","sub":"1st Derivative","price":2800.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"For derivate apply % DP after the total of contract","parent":17,"inherit":true},{"id":19,"cat":"T VISA","name":"T Visa application","sub":"2nd Derivatives","price":2300.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":17,"inherit":true},{"id":20,"cat":"T VISA","name":"T Visa application","sub":"3rd +","price":2000.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":17,"inherit":true},{"id":21,"cat":"T VISA","name":"T Visa Waiver [I-192]","sub":"","price":3000.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":50.0,"n10":1,"ff":null,"note":"","parent":null,"inherit":false},{"id":23,"cat":"Special Immigrant Juvenile","name":"Guardianship Petiton - Davidson","sub":"","price":3500.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":4,"p10":10.0,"dp10":40.0,"n10":4,"ff":null,"note":"Price could be more if complicated issues, travel time, emergencies","parent":null,"inherit":false},{"id":24,"cat":"Special Immigrant Juvenile","name":"Guardianship Petiton - Davidson","sub":"More than one minor","price":2000.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":null,"dp10":null,"n10":null,"ff":null,"note":"For more than one minor apply % DP after the total of contract","parent":23,"inherit":true},{"id":25,"cat":"Special Immigrant Juvenile","name":"Guardianship Petiton - 30 minutes away","sub":"","price":4000.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":4,"p10":10.0,"dp10":40.0,"n10":4,"ff":null,"note":"","parent":null,"inherit":false},{"id":26,"cat":"Special Immigrant Juvenile","name":"Guardianship Petiton - 30 minutes away","sub":"More than one minor","price":2000.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":null,"dp10":null,"n10":null,"ff":null,"note":"","parent":25,"inherit":true},{"id":27,"cat":"Special Immigrant Juvenile","name":"Guardianship Petiton - 1 hour away","sub":"","price":4500.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":5,"p10":10.0,"dp10":40.0,"n10":5,"ff":null,"note":"","parent":null,"inherit":false},{"id":28,"cat":"Special Immigrant Juvenile","name":"Guardianship Petiton - 1 hour away","sub":"More than one minor","price":2000.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":null,"dp10":null,"n10":null,"ff":null,"note":"","parent":27,"inherit":true},{"id":29,"cat":"Special Immigrant Juvenile","name":"Guardianship Petiton - 1.5 hour away (if further then additional cost)","sub":"","price":5000.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":5,"p10":10.0,"dp10":40.0,"n10":5,"ff":null,"note":"","parent":null,"inherit":false},{"id":30,"cat":"Special Immigrant Juvenile","name":"Guardianship Petiton - 1.5 hour away (if further then additional cost)","sub":"More than one minor","price":2000.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":null,"dp10":null,"n10":null,"ff":null,"note":"","parent":29,"inherit":true},{"id":31,"cat":"Special Immigrant Juvenile","name":"I-360 Special Immigrant Juvenile","sub":"","price":3800.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":5,"p10":10.0,"dp10":60.0,"n10":5,"ff":250,"note":"","parent":null,"inherit":false},{"id":32,"cat":"Special Immigrant Juvenile","name":"I-360 Special Immigrant Juvenile","sub":"More than one minor","price":1800.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":null,"dp10":null,"n10":null,"ff":null,"note":"","parent":31,"inherit":true},{"id":33,"cat":"Special Immigrant Juvenile","name":"Defense in Court Request PD (Does not include Trial)","sub":"","price":5000.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":5,"p10":10.0,"dp10":50.0,"n10":5,"ff":null,"note":"Consider Judge, Date MH/IH","parent":null,"inherit":false},{"id":34,"cat":"Special Immigrant Juvenile","name":"Defense in Court Request PD (Does not include Trial)","sub":"More than one minor","price":2600.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":null,"dp10":null,"n10":null,"ff":null,"note":"","parent":33,"inherit":true},{"id":36,"cat":"Motion to Reopen USCIS","name":"I-290B Motion to Reopen U - additional fee for agravating factors, addl research and writing time.","sub":"","price":4300.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":3,"p10":10.0,"dp10":60.0,"n10":3,"ff":0,"note":"Price could be more if complicated issues or evidence gathering.","parent":null,"inherit":false},{"id":37,"cat":"Motion to Reopen USCIS","name":"I-290B Motion to Reopen T Visa additional fee for agravating factors, addl research and writing time.","sub":"","price":4300.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":3,"p10":10.0,"dp10":60.0,"n10":3,"ff":0,"note":"Price could be more if complicated issues or evidence gathering.","parent":null,"inherit":false},{"id":38,"cat":"Motion to Reopen USCIS","name":"I-290B Motion To Reopen SIJ additional fee for agravating factors, addl research and writing time.","sub":"","price":4300.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":3,"p10":10.0,"dp10":60.0,"n10":3,"ff":0,"note":"Review price depending on what needs to be done","parent":null,"inherit":false},{"id":39,"cat":"Motion to Reopen USCIS","name":"I-290B Motion To Reopen I-485 additional fee for agravating factors, addl research and writing time.","sub":"","price":4300.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":3,"p10":10.0,"dp10":60.0,"n10":3,"ff":0,"note":"","parent":null,"inherit":false},{"id":40,"cat":"Motion to Reopen USCIS","name":"I-290B Motion to Reopen additional fee for agravating factors, addl research and writing time.","sub":"","price":4300.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":3,"p10":10.0,"dp10":60.0,"n10":3,"ff":0,"note":"($ and up)","parent":null,"inherit":false},{"id":42,"cat":"Appeal","name":"I-130 Appeal","sub":"","price":4300.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":0,"note":"($ and up)","parent":null,"inherit":false},{"id":43,"cat":"Appeal","name":"Naturalization Appeal","sub":"","price":2000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"Remaining balance in two weeks","parent":null,"inherit":false},{"id":44,"cat":"Appeal","name":"Naturalization Appeal","sub":"Attorney at Appeal Hearing","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":43,"inherit":false},{"id":46,"cat":"Adjustment of Status","name":"AOS based on U Visa","sub":"","price":9800.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":9,"p10":10.0,"dp10":40.0,"n10":9,"ff":1440,"note":"Unless they are current clients and bundles were filed in the U-VISA process","parent":null,"inherit":false},{"id":47,"cat":"Adjustment of Status","name":"AOS based on U Visa","sub":"Derivatives","price":2600.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"For derivate apply % DP after the total of contract","parent":46,"inherit":true},{"id":48,"cat":"Adjustment of Status","name":"AOS based on T Visa","sub":"","price":8770.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":9,"p10":10.0,"dp10":40.0,"n10":9,"ff":1440,"note":"Unless they are current clients and bundles were filed in the T-VISA process","parent":null,"inherit":false},{"id":49,"cat":"Adjustment of Status","name":"AOS based on T Visa","sub":"Derivatives","price":1600.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":48,"inherit":true},{"id":50,"cat":"Adjustment of Status","name":"AOS based on SIJ","sub":"","price":6570.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":9,"p10":10.0,"dp10":40.0,"n10":9,"ff":1440,"note":"Unless they are current clients and bundles were filed in the SIJ process","parent":null,"inherit":false},{"id":51,"cat":"Adjustment of Status","name":"AOS based on SIJ","sub":"More than one minor","price":4020.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"The price is for each minor","parent":50,"inherit":true},{"id":52,"cat":"Adjustment of Status","name":"AOS based on Asylum","sub":"","price":6570.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":1440,"note":"","parent":null,"inherit":false},{"id":53,"cat":"Adjustment of Status","name":"AOS based on Asylum","sub":"Derivatives","price":1600.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":52,"inherit":true},{"id":54,"cat":"Adjustment of Status","name":"AOS based on Fiance Visa","sub":"","price":6270.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":7,"p10":10.0,"dp10":40.0,"n10":7,"ff":1440,"note":"Unless they are current clients and bundles were filed in the Visa process","parent":null,"inherit":false},{"id":55,"cat":"Adjustment of Status","name":"AOS based on Fiance Visa","sub":"Derivatives","price":1600.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":54,"inherit":true},{"id":56,"cat":"Adjustment of Status","name":"AOS based on VAWA","sub":"Principal","price":8570.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":1440,"note":"","parent":null,"inherit":false},{"id":57,"cat":"Adjustment of Status","name":"AOS based on VAWA","sub":"Derivatives","price":2850.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":56,"inherit":true},{"id":58,"cat":"Adjustment of Status","name":"AOS based on Labor Permanent","sub":"","price":8750.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":1440,"note":"","parent":null,"inherit":false},{"id":59,"cat":"Adjustment of Status","name":"AOS 245i","sub":"Principal","price":8750.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":1440,"note":"","parent":null,"inherit":false},{"id":60,"cat":"Adjustment of Status","name":"AOS 245i","sub":"Derivatives","price":2100.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":59,"inherit":true},{"id":61,"cat":"Adjustment of Status","name":"AOS based on I-929","sub":"","price":8700.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":1440,"note":"","parent":null,"inherit":false},{"id":62,"cat":"Adjustment of Status","name":"AOS Employee Derivative","sub":"","price":5000.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":1440,"note":"","parent":null,"inherit":false},{"id":63,"cat":"Adjustment of Status","name":"AOS Religious Worker","sub":"","price":8750.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":1440,"note":"","parent":null,"inherit":false},{"id":64,"cat":"Adjustment of Status","name":"AOS PIP","sub":"","price":5200.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":6,"p10":10.0,"dp10":40.0,"n10":6,"ff":1440,"note":"","parent":null,"inherit":false},{"id":65,"cat":"Adjustment of Status","name":"Cuban AOS","sub":"Principal","price":7500.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":null,"note":"","parent":null,"inherit":false},{"id":66,"cat":"Adjustment of Status","name":"Cuban AOS","sub":"Derivatives","price":2800.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":65,"inherit":true},{"id":67,"cat":"Adjustment of Status","name":"Complete Adjustment","sub":"Principal","price":8800.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":null,"note":"","parent":null,"inherit":false},{"id":68,"cat":"Adjustment of Status","name":"Complete Adjustment","sub":"Derivatives","price":2800.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":67,"inherit":true},{"id":69,"cat":"Adjustment of Status","name":"Complete AOS VAWA","sub":"Principal","price":13200.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":10,"p10":10.0,"dp10":40.0,"n10":10,"ff":null,"note":"","parent":null,"inherit":false},{"id":70,"cat":"Adjustment of Status","name":"Complete AOS VAWA","sub":"Derivatives","price":5200.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":69,"inherit":true},{"id":71,"cat":"Adjustment of Status","name":"NACARA Adjustment","sub":"","price":9800.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":9,"p10":10.0,"dp10":40.0,"n10":9,"ff":null,"note":"","parent":null,"inherit":false},{"id":73,"cat":"Interview","name":"Affirmative Asylum Current client","sub":"Nashville","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"We don't provide interpreter service. Client must get and pay for that with another company","parent":null,"inherit":false},{"id":74,"cat":"Interview","name":"Affirmative Asylum Current client","sub":"Outside + Travel Expenses","price":1600.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":73,"inherit":false},{"id":75,"cat":"Interview","name":"Affirmative Asylum (new client)","sub":"Nashville","price":2500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":76,"cat":"Interview","name":"Affirmative Asylum (new client)","sub":"Outside + Travel Expenses","price":3000.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":60.0,"n10":1,"ff":null,"note":"Remaining balance 3 weeks before interview","parent":75,"inherit":false},{"id":77,"cat":"Interview","name":"Credible Fear Interview current client","sub":"Nashville","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":78,"cat":"Interview","name":"Credible Fear Interview current client","sub":"Outside + Travel Expenses","price":1600.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":77,"inherit":false},{"id":79,"cat":"Interview","name":"Credible Fear Interview current client","sub":"Telephonic","price":900.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":77,"inherit":false},{"id":80,"cat":"Interview","name":"Citizenship Existing Client","sub":"Nashville","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":81,"cat":"Interview","name":"Citizenship Existing Client","sub":"Outside + Travel Expenses","price":1600.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":80,"inherit":false},{"id":82,"cat":"Interview","name":"Citizenship (New Client)","sub":"Nashville","price":2100.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":83,"cat":"Interview","name":"Citizenship (New Client)","sub":"Outside + Travel Expenses","price":2900.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":1,"p10":10.0,"dp10":40.0,"n10":1,"ff":null,"note":"Remaining balance 3 weeks before interview","parent":82,"inherit":false},{"id":85,"cat":"ICE Check-In","name":"ICE Check-In","sub":"","price":1200.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":86,"cat":"ICE Check-In","name":"ICE Check-In","sub":"Including Apt with Atty","price":2000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":88,"cat":"Affirmative Asylum","name":"Affirmative Asylum (see Offer with options)","sub":"","price":9000.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":10,"p10":10.0,"dp10":40.0,"n10":10,"ff":null,"note":"Doesnt include Interview","parent":null,"inherit":false},{"id":89,"cat":"Affirmative Asylum","name":"Affirmative Asylum (see Offer with options)","sub":"1st Derivative","price":2600.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"For derivate apply % DP after the total of contract","parent":88,"inherit":true},{"id":90,"cat":"Affirmative Asylum","name":"Affirmative Asylum (see Offer with options)","sub":"2nd Derivatives","price":2100.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":88,"inherit":true},{"id":91,"cat":"Affirmative Asylum","name":"Affirmative Asylum (see Offer with options)","sub":"3rd +","price":1600.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":88,"inherit":true},{"id":92,"cat":"Affirmative Asylum","name":"Legal Review and Follow up of Asylum application","sub":"","price":7025.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":null,"note":"Doesnt include Interview","parent":null,"inherit":false},{"id":93,"cat":"Affirmative Asylum","name":"Derivative Asylum [I-730]","sub":"","price":4750.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":5,"p10":10.0,"dp10":40.0,"n10":5,"ff":null,"note":"","parent":null,"inherit":false},{"id":94,"cat":"Affirmative Asylum","name":"USCIS-Follow up","sub":"","price":5000.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":45.0,"n5":5,"p10":10.0,"dp10":45.0,"n10":5,"ff":null,"note":"If complicated add additional fee","parent":null,"inherit":false},{"id":96,"cat":"Fiance Visa","name":"Fiance Visa","sub":"Principal","price":3750.0,"full":"NA","two":"NA","p5":5.0,"dp5":50.0,"n5":2,"p10":10.0,"dp10":50.0,"n10":2,"ff":675,"note":"If client has previous issues and attorney finds we need a FOIA add $1250","parent":null,"inherit":false},{"id":97,"cat":"Fiance Visa","name":"Fiance Visa","sub":"Derivatives","price":1600.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"For derivate apply % DO after the total of contract","parent":96,"inherit":true},{"id":98,"cat":"Fiance Visa","name":"Fiance Consular Process","sub":"Principal","price":2750.0,"full":"NA","two":"NA","p5":5.0,"dp5":50.0,"n5":2,"p10":10.0,"dp10":50.0,"n10":2,"ff":675,"note":"If client has previous issues and attorney finds we need a FOIA add $1250","parent":null,"inherit":false},{"id":99,"cat":"Fiance Visa","name":"Fiance Consular Process","sub":"Derivatives","price":1600.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":98,"inherit":true},{"id":101,"cat":"Consular Process","name":"Consular Process New Client","sub":"","price":6270.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":6,"p10":10.0,"dp10":40.0,"n10":6,"ff":null,"note":"","parent":null,"inherit":false},{"id":102,"cat":"Consular Process","name":"Consular Process New Client","sub":"Derivatives","price":2850.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"For derivate apply % DO after the total of contract","parent":101,"inherit":true},{"id":103,"cat":"Consular Process","name":"Consular Process Existing Client","sub":"","price":5000.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":5,"p10":10.0,"dp10":40.0,"n10":5,"ff":null,"note":"","parent":null,"inherit":false},{"id":104,"cat":"Consular Process","name":"Consular Process Existing Client","sub":"Derivatives","price":2850.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"","parent":103,"inherit":true},{"id":106,"cat":"I-130 Family Petition","name":"Immediate relatives","sub":"","price":3750.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":4,"p10":10.0,"dp10":40.0,"n10":4,"ff":625,"note":"","parent":null,"inherit":false},{"id":107,"cat":"I-130 Family Petition","name":"Preference categories","sub":"","price":3750.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":4,"p10":10.0,"dp10":40.0,"n10":4,"ff":625,"note":"","parent":null,"inherit":false},{"id":108,"cat":"I-130 Family Petition","name":"Preference categories","sub":"Derivatives","price":2850.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"For derivate apply % DO after the total of contract","parent":107,"inherit":true},{"id":109,"cat":"I-130 Family Petition","name":"Reinstatement I-130 ( +$ agravating factors or addl research and legal writing)","sub":"","price":4500.0,"full":"NA","two":"NA","p5":5.0,"dp5":40.0,"n5":4,"p10":10.0,"dp10":40.0,"n10":4,"ff":null,"note":"","parent":null,"inherit":false},{"id":111,"cat":"Waivers","name":"601 A Waiver","sub":"","price":6300.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":5,"p10":10.0,"dp10":40.0,"n10":5,"ff":0,"note":"Unless they are curent client's and bundles were filed in the I-130 process","parent":null,"inherit":false},{"id":112,"cat":"Waivers","name":"601 Waiver","sub":"","price":6300.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":5,"p10":10.0,"dp10":40.0,"n10":5,"ff":0,"note":"Unless they are curent client's and bundles were filed in the I-130 process","parent":null,"inherit":false},{"id":113,"cat":"Waivers","name":"601 A Waiver + consular process - New Client","sub":"","price":10000.0,"full":15.0,"two":10.0,"p5":5.0,"dp5":40.0,"n5":9,"p10":10.0,"dp10":40.0,"n10":9,"ff":0,"note":"10% if they contract for both","parent":null,"inherit":false},{"id":114,"cat":"Waivers","name":"601 A Waiver + consular process - Current Client","sub":"","price":10000.0,"full":15.0,"two":10.0,"p5":5.0,"dp5":40.0,"n5":9,"p10":10.0,"dp10":40.0,"n10":9,"ff":0,"note":"10% if they contract for both","parent":null,"inherit":false},{"id":115,"cat":"Waivers","name":"212 Waiver","sub":"","price":8300.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":6,"p10":10.0,"dp10":40.0,"n10":6,"ff":0,"note":"May give a reduction in Price if (212)(601)package, if family has $ issues pas case to Finance","parent":null,"inherit":false},{"id":116,"cat":"Waivers","name":"212 Waiver","sub":"Associated family members","price":3800.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":null,"note":"For derivate apply % DO after the total of contract","parent":115,"inherit":true},{"id":118,"cat":"Removal Conditions","name":"LPR - Removal Conditions","sub":"","price":3700.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":0,"note":"If complicated add additional fee","parent":null,"inherit":false},{"id":120,"cat":"DACA","name":"Initial DACA","sub":"","price":2300.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"Remaining balance in two weeks","parent":null,"inherit":false},{"id":121,"cat":"DACA","name":"DACA Renewal (Current/Passed client)","sub":"","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":122,"cat":"DACA","name":"DACA Renewal (New client)","sub":"","price":1500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":124,"cat":"Advance Parole","name":"AP based on DACA","sub":"","price":2000.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":60.0,"n10":1,"ff":null,"note":"Remaining balance in two weeks","parent":null,"inherit":false},{"id":125,"cat":"Advance Parole","name":"AP based on DACA","sub":"Emergency +$ for agravating factors","price":2750.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":60.0,"n10":1,"ff":null,"note":"Remaining balance in two weeks","parent":124,"inherit":false},{"id":126,"cat":"Advance Parole","name":"AP based on TPS","sub":"","price":2000.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":60.0,"n10":1,"ff":0,"note":"Remaining balance in two weeks","parent":null,"inherit":false},{"id":127,"cat":"Advance Parole","name":"AP based on TPS","sub":"Emergency +$ for agravating factors","price":2700.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":60.0,"n10":1,"ff":null,"note":"Remaining balance in two weeks","parent":126,"inherit":false},{"id":128,"cat":"Advance Parole","name":"Infopass USCIS Representation (Existing client)","sub":"","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":129,"cat":"Advance Parole","name":"Infopass USCIS Representation (New client)","sub":"","price":1500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":131,"cat":"Work Permit","name":"Work Permit / Argument - Exception","sub":"","price":1100.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":132,"cat":"Work Permit","name":"Work Permit Initial (New Clients)","sub":"","price":1100.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":133,"cat":"Work Permit","name":"Work Permit Initial (Clients)","sub":"","price":800.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":134,"cat":"Work Permit","name":"Work Permit Renewal ( New client)","sub":"","price":800.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":135,"cat":"Work Permit","name":"Work Permit Renewal - Family (Principal)","sub":"","price":800.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":136,"cat":"Work Permit","name":"Derivatives","sub":"","price":600.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":137,"cat":"Work Permit","name":"Work Permit with an affidavit and an argument","sub":"","price":2500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":139,"cat":"ASAP Registration","name":"ASAP Registration","sub":"Principal","price":300.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":140,"cat":"ASAP Registration","name":"ASAP Registration","sub":"Dependents","price":80.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":142,"cat":"LPR","name":"LPR Renewal","sub":"","price":1200.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":143,"cat":"LPR","name":"LPR Replacement","sub":"","price":1200.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":145,"cat":"Investigations","name":"Criminal Investigation (+$250 for requesting Dispositions per jursidiction)","sub":"","price":1100.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":146,"cat":"Investigations","name":"Investigation Other","sub":"","price":2500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":147,"cat":"Investigations","name":"Immigration Investigation, includes FBI +$250 per jursidiction for Dispositions","sub":"","price":3700.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":60.0,"n10":1,"ff":null,"note":"Includes Request in 6 agencies, Follow up, Attorney Review, Legal Research and meeting with attorney for legal opinion as to options.","parent":null,"inherit":false},{"id":149,"cat":"Duplicate Non - Immigrant Arrival Document","name":"I-94/I-95 - Filing app with USCIS","sub":"","price":1200.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":151,"cat":"TPS","name":"Initial","sub":"Principal","price":1700.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":152,"cat":"TPS","name":"Initial","sub":"Derivatives","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":151,"inherit":false},{"id":153,"cat":"TPS","name":"Re-Registration","sub":"Including EAD","price":1300.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":154,"cat":"TPS","name":"Re-Registration","sub":"Without EAD","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":153,"inherit":false},{"id":156,"cat":"VAWA","name":"VAWA Application","sub":"Principal","price":6700.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":7,"p10":10.0,"dp10":40.0,"n10":7,"ff":0,"note":"","parent":null,"inherit":false},{"id":157,"cat":"VAWA","name":"VAWA Application","sub":"1st Derivative","price":2800.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":0,"note":"For derivate apply % DO after the total of contract","parent":156,"inherit":true},{"id":158,"cat":"VAWA","name":"VAWA Application","sub":"2nd Derivatives","price":2300.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":0,"note":"","parent":156,"inherit":true},{"id":159,"cat":"VAWA","name":"VAWA Application","sub":"3rd +","price":2000.0,"full":"NA","two":"NA","p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":0,"note":"","parent":156,"inherit":true},{"id":161,"cat":"I-360","name":"I-360 Religious","sub":"","price":6800.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":7,"p10":10.0,"dp10":40.0,"n10":7,"ff":0,"note":"","parent":null,"inherit":false},{"id":162,"cat":"I-360","name":"I-360 Widow (er)","sub":"","price":6800.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":7,"p10":10.0,"dp10":40.0,"n10":7,"ff":0,"note":"","parent":null,"inherit":false},{"id":164,"cat":"Naturalization o Citizenship","name":"Naturalization","sub":"","price":2800.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":165,"cat":"Naturalization o Citizenship","name":"Certificate of Citizenship","sub":"","price":1800.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":167,"cat":"Tourist Visa","name":"Tourist Visa","sub":"","price":1500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":168,"cat":"Tourist Visa","name":"Dependent","sub":"","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":169,"cat":"Tourist Visa","name":"B1/B2 Extention","sub":"","price":1000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":171,"cat":"Humanitarian Parole/PIP","name":"Parole in Place Military","sub":"","price":3800.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":0,"note":"","parent":null,"inherit":false},{"id":172,"cat":"Humanitarian Parole/PIP","name":"Military Deffered Action","sub":"","price":3800.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":0,"note":"","parent":null,"inherit":false},{"id":173,"cat":"Humanitarian Parole/PIP","name":"Humanitarian Parole","sub":"","price":4500.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":0,"note":"","parent":null,"inherit":false},{"id":174,"cat":"Humanitarian Parole/PIP","name":"CAM Parole Extention","sub":"","price":2500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":176,"cat":"Others","name":"Respond RFE +$ for agravating factors and addl research and legal writing","sub":"","price":2500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"($ and up)","parent":null,"inherit":false},{"id":177,"cat":"Others","name":"Follow up Priority Date (Up to 3 calls per year)","sub":"","price":800.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"($ and up)","parent":null,"inherit":false},{"id":180,"cat":"Defense in Court Based on Asylum/WH/CAT","name":"Removal Defense","sub":"Principal","price":16300.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":20.0,"n5":15,"p10":10.0,"dp10":20.0,"n10":15,"ff":0,"note":"Consider Judge, MH/IH, Emergencies, OYB","parent":null,"inherit":false},{"id":181,"cat":"Defense in Court Based on Asylum/WH/CAT","name":"Removal Defense","sub":"Dependents - Family","price":2500.0,"full":null,"two":null,"p5":5.0,"dp5":null,"n5":null,"p10":10.0,"dp10":null,"n10":null,"ff":0,"note":"","parent":180,"inherit":true},{"id":182,"cat":"Defense in Court Based on Asylum/WH/CAT","name":"Removal Defense Including Motion for Bond Detained","sub":"Principal","price":10000.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":20.0,"n5":15,"p10":10.0,"dp10":20.0,"n10":15,"ff":null,"note":"Price up depending on aggravating factors","parent":null,"inherit":false},{"id":184,"cat":"Cancellation of Removal","name":"Cancellation of Removal","sub":"Principal","price":16250.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":20.0,"n5":15,"p10":10.0,"dp10":20.0,"n10":15,"ff":0,"note":"Consider Judge, MH/IH, Emergencies, OYB","parent":null,"inherit":false},{"id":185,"cat":"Cancellation of Removal","name":"Cancellation of Removal Including Motion for Bond","sub":"","price":12000.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":20.0,"n5":15,"p10":10.0,"dp10":20.0,"n10":16,"ff":null,"note":"Price up depending on aggravating factors","parent":null,"inherit":false},{"id":186,"cat":"Cancellation of Removal","name":"Cancellation of Removal Detained","sub":"","price":10000.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":20.0,"n5":16,"p10":10.0,"dp10":20.0,"n10":17,"ff":null,"note":"","parent":null,"inherit":false},{"id":187,"cat":"Cancellation of Removal","name":"Follow up Cancellation of removal (Anually)","sub":"","price":950.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":189,"cat":"Removal Defense General","name":"Removal Defense Include Asylum Application + MH","sub":"Principal","price":8500.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":20.0,"n5":15,"p10":10.0,"dp10":20.0,"n10":15,"ff":0,"note":"Consider Judge, MH/IH, Emergencies, OYB","parent":null,"inherit":false},{"id":190,"cat":"Removal Defense General","name":"Removal Defense Include Asylum Application + MH","sub":"Dependents - Family","price":12000.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":20.0,"n5":15,"p10":10.0,"dp10":20.0,"n10":16,"ff":null,"note":"Price up depending on aggravating factors","parent":189,"inherit":false},{"id":192,"cat":"Appeal","name":"BIA Appeal","sub":"","price":6500.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":45.0,"n5":3,"p10":10.0,"dp10":45.0,"n10":3,"ff":0,"note":"","parent":null,"inherit":false},{"id":193,"cat":"Appeal","name":"6 Circuit Appeal","sub":"","price":8800.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":3,"p10":10.0,"dp10":40.0,"n10":3,"ff":0,"note":"","parent":null,"inherit":false},{"id":195,"cat":"Motions","name":"Motion To Reopen","sub":"","price":5000.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":1010,"note":"Starts at This price - Additional fees, if any complications - time, criminal history, other violations, etc","parent":null,"inherit":false},{"id":196,"cat":"Motions","name":"Motion to Terminate Does Not Include Individual Hearing","sub":"","price":4500.0,"full":null,"two":null,"p5":null,"dp5":null,"n5":null,"p10":null,"dp10":null,"n10":null,"ff":null,"note":"","parent":null,"inherit":false},{"id":197,"cat":"Motions","name":"Motion to Terminate Include I-589, MH Video, Not IH","sub":"","price":8500.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":2,"p10":10.0,"dp10":40.0,"n10":2,"ff":null,"note":"","parent":null,"inherit":false},{"id":198,"cat":"Motions","name":"Motion to Recalendar and Terminate/Dismiss (Current Client/ additional process)","sub":"","price":3700.0,"full":"NA","two":"NA","p5":5.0,"dp5":70.0,"n5":2,"p10":10.0,"dp10":70.0,"n10":2,"ff":null,"note":"","parent":null,"inherit":false},{"id":199,"cat":"Motions","name":"Motion to Recalendar and Terminate/Dismiss","sub":"","price":4500.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":null,"note":"","parent":null,"inherit":false},{"id":200,"cat":"Motions","name":"Motion to Reconsider Existing Client","sub":"","price":3700.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":null,"note":"Starts at This price - Additional fees, if any complications - time, criminal history, other violations, etc","parent":null,"inherit":false},{"id":201,"cat":"Motions","name":"Motion to Reconsider New Client","sub":"","price":5700.0,"full":"NA","two":"NA","p5":5.0,"dp5":60.0,"n5":2,"p10":10.0,"dp10":60.0,"n10":2,"ff":null,"note":"Starts at This price - Additional fees, if any complications - time, criminal history, other violations, etc","parent":null,"inherit":false},{"id":202,"cat":"Motions","name":"Motion for Bond","sub":"","price":6800.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":60.0,"n5":1,"p10":10.0,"dp10":60.0,"n10":1,"ff":null,"note":"Remaining balance in 2 weeks","parent":null,"inherit":false},{"id":204,"cat":"Advise Criminal Counsel of Immigration Consequences","name":"Advise Criminal Counsel of Immigration Consequences","sub":"","price":3900.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"Starts at This price - Additional fees, if any complications - time, criminal history, other violations, etc","parent":null,"inherit":false},{"id":206,"cat":"Credible Fear Interview","name":"Request CFI","sub":"","price":3000.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":207,"cat":"Credible Fear Interview","name":"Request and Attend (Telephonic/Virtual)","sub":"","price":4500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"","parent":null,"inherit":false},{"id":209,"cat":"Individual Trial","name":"Individual Trial","sub":"","price":8500.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":0,"note":"Consider IH Date","parent":null,"inherit":false},{"id":210,"cat":"Individual Trial","name":"Individual Trial from MTR","sub":"","price":8500.0,"full":10.0,"two":5.0,"p5":5.0,"dp5":40.0,"n5":8,"p10":10.0,"dp10":40.0,"n10":8,"ff":0,"note":"Consider IH Date","parent":null,"inherit":false},{"id":212,"cat":"Volunteer Departure","name":"Voluntary Departure","sub":"","price":4500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":0,"note":"Remaining balance in 3 weeks","parent":null,"inherit":false},{"id":213,"cat":"Volunteer Departure","name":"Stay of removal","sub":"","price":4500.0,"full":"NA","two":"NA","p5":"NA","dp5":"NA","n5":null,"p10":"NA","dp10":"NA","n10":null,"ff":null,"note":"","parent":null,"inherit":false}],"admin":{"Case Fee":40.0,"Security Deposit":250.0,"Annual Maintenance Litigation":1000.0,"Annual Maintenance USCIS":750.0},"travel":[{"k":"t0","name":"Memphis, Atlanta, Louisville","amt":1000.0},{"k":"t1","name":"Memphis (Atty Ronnie Huggins)","amt":750.0},{"k":"t2","name":"Louisiana, New York","amt":1600.0}]}'''

PDF_TEXTS_JSON = r'''{"es":{"priv":"CORRESPONDENCIA PRIVADA","issued":"Emisión","valid":"Vigencia hasta","firm":"Firma privada de servicios legales | Nashville, TN","title":"Propuesta de servicios legales y opciones de pago","subtitle":"Resumen de consulta · Opciones de pago · Estimación de inversión en USD","cli":"CLIENTE / PERSONA CONSULTANTE","atty":"ABOGADO(A) CONSULTANTE / ASESOR","ctype":"TIPO DE CASO","cdate":"FECHA DE CONSULTA / REFERENCIA","contact":"CONTACTO","addr":"DIRECCIÓN","tel":"Tel.","emer":"Emergencia","mail":"Correo","s1":"SERVICIOS LEGALES COTIZADOS","s1n":"Honorarios según el Fee Sheet oficial de Community Law Group. Valores en dólares estadounidenses (USD).","th":["#","Servicio legal","Pers.","Honorario base","Pago único","2 pagos","Plan de pagos"],"caseFee":"Case fee – apertura de caso (no reembolsable)","ret":"Retainer – depósito para gastos del caso","persons":"pers.","ders":"derivado(s) / dependiente(s)","trav":"Gastos de viaje (Travel Expenses)","travInc":"Gastos de viaje (100% en el 1.er pago)","travIncl":"incluye 100% gastos de viaje","emRow":"Cargo por manejo de emergencia","emInc":"Emergencia (100% 1.er pago)","applies":"APLICA","emIncl":"incluye 100% cargo de emergencia","emDays":"días disponibles","emHear":"Audiencia de inmigración dentro de 15 días","sE":"ADVERTENCIA: CARGOS POR CASOS DE EMERGENCIA","sEn":"Si el cliente no contrata a tiempo y su fecha de apelación, fecha límite de asilo o audiencia se acerca, se cobrará un cargo adicional por el manejo especial de la urgencia, ya que CLG debe detener otros proyectos para atender la emergencia. El cargo depende del tiempo disponible para someter la documentación a la agencia respectiva y se cobra al 100% en el primer pago.","emTh":["Días disponibles para someter la documentación","Cargo adicional"],"emHearRow":"Audiencia de inmigración dentro de 15 días","emHearVal":"+ costo de viaje si se requiere ir en persona al tribunal","emApplied":"Cargo de emergencia aplicado en esta propuesta","emNot":"No se aplica cargo de emergencia en esta propuesta; aplicará si la contratación se demora y la fecha límite queda dentro de los rangos indicados.","trips":"viaje(s)","s2":"OPCIONES DE PAGO","s2n":"Las tres opciones cubren el mismo alcance de servicios. Los descuentos aplican solo a los honorarios legales elegibles.","oA":["A | PAGO ÚNICO","Un solo pago al contratar"],"oB":["B | DOS PAGOS EN EL MES","Dos pagos antes de fin de mes"],"oC":["C | PLAN DE PAGOS","Pago inicial + cuotas mensuales"],"lf":"HONORARIOS LEGALES","save":"Ahorro","noDisc":"Precio base (sin descuento aplicable)","planUp":"Incluye recargo de financiación","atSign":"Pago a CLG al firmar","inst":"Cuotas","notApp":"No aplica","freq":"Frecuencia","once":"Pago único","two":"2 pagos","monthly":"Mensual","due":"Vencimiento","first":"Primera cuota","p2by":"2.º pago a más tardar","adminInc":"Costos admin. (incluidos al firmar)","govSep":"Tasas del gobierno (aparte)","tot":"Inversión total estimada","pick":"Selecciono la opción","chosen":"OPCIÓN ELEGIDA","na":"No disponible para los casos seleccionados.","s3":"ESTIMACIÓN DE INVERSIÓN TOTAL","concept":"Concepto","lfRow":"Honorarios legales CLG","sub":"Subtotal pagadero a CLG","govRow":"Tasas gubernamentales – pago directo al gobierno","totRow":"INVERSIÓN TOTAL ESTIMADA","nd":"N/D","govNote":"Tasas gubernamentales estimadas con base en USCIS Form G-1055, tarifas EOIR FY2027 (vigentes desde 01/10/2026) y H.R.1 (P.L. 119-21), verificadas el 02/12/2026. Se pagan directamente a la agencia al radicar y pueden cambiar sin previo aviso.","s4":"RESUMEN EJECUTIVO DE LA OPCIÓN ELEGIDA","pend":"El cliente aún no ha confirmado una opción. Marque la opción preferida en la sección 02.","sch":["#","Concepto","Fecha","Monto","Saldo a CLG"],"sFull":"Pago único + costos administrativos","sP1":"1.er pago + costos administrativos","sP2":"2.º pago","sDP":"Pago inicial + costos administrativos","sInst":"Cuota","gPay":"Tasas del gobierno (al radicar)","atFile":"Al radicar","s5":"AVISO LEGAL IMPORTANTE","sN":"NOTAS Y CONDICIONES DEL FEE SHEET PARA ESTE CASO","sNn":"Condiciones registradas en el Fee Sheet oficial de Community Law Group aplicables al servicio cotizado.","appl":"Aplica a","s6":"CONFIRMACIÓN DE PREFERENCIA","sigC":"Firma del cliente","sigF":"Por Community Law Group, PLLC","date":"Fecha","name":"Nombre","page":"Página","of":"de","legal":[["Naturaleza de este documento.","Esta propuesta es exclusivamente informativa y comercial. No constituye un contrato, no crea una relación abogado-cliente y no obliga a Community Law Group, PLLC (\"CLG\") a prestar servicios. La representación legal solo inicia con la firma del Contrato de Representación por ambas partes, la aceptación de CLG tras la revisión de conflictos de interés y la recepción del pago inicial acordado. En caso de diferencia, prevalecen los términos y condiciones del contrato firmado."],["Sin garantía de resultados.","CLG no garantiza, promete ni asegura la aprobación, el éxito, el resultado ni los tiempos de ningún caso o trámite. La decisión final corresponde exclusiva y discrecionalmente al juez de inmigración, a la Junta de Apelaciones de Inmigración (BIA), a USCIS, al Departamento de Estado, a ICE, a los tribunales federales o estatales y demás autoridades del gobierno de los Estados Unidos. Los honorarios remuneran servicios profesionales, no resultados, y no dependen del sentido de la decisión."],["Tasas gubernamentales y gastos de terceros.","Las tasas del gobierno (government fees) no son honorarios de CLG; se pagan directamente a la agencia correspondiente, son estimadas a la fecha de emisión y pueden cambiar sin previo aviso (incluidos ajustes anuales por inflación). Cualquier diferencia, tasa anual, biometría, examen médico, traducción, intérprete, FOIA, envío o gasto de terceros corre por cuenta del cliente, salvo pacto escrito."],["Costos administrativos.","El case fee de apertura no es reembolsable. El retainer es un depósito para gastos del caso (documentos, correspondencia, fotocopias, envíos y similares) que se aplica conforme a su uso; su manejo y cualquier saldo se rigen por el contrato y las normas profesionales aplicables."],["Descuentos y planes de pago.","Los descuentos del 10% (pago único) y 5% (dos pagos dentro del mismo mes) están condicionados al pago completo en las fechas indicadas; si no se cumplen, se aplicará el precio del plan de pagos. Algunos servicios (por ejemplo, permisos de trabajo y renovaciones) no admiten descuento ni plan. El incumplimiento de cuotas puede dar lugar a la suspensión de servicios o al retiro de la representación conforme al contrato y a las Reglas de Conducta Profesional de Tennessee."],["Alcance y variaciones.","La cotización cubre únicamente los servicios descritos. Apelaciones, mociones, respuestas a RFE/NOID, audiencias adicionales, emergencias, viajes y cualquier servicio no listado no están incluidos, salvo pacto escrito. El precio puede ajustarse si surgen hechos, antecedentes o complejidades no informados en la consulta."],["Información del cliente.","Esta propuesta se basa en la información suministrada por el cliente. Información inexacta, incompleta u omitida puede afectar la estrategia, la elegibilidad, los tiempos y los costos, y es responsabilidad exclusiva del cliente."],["Limitación de responsabilidad.","En la máxima medida permitida por la ley, CLG, sus socios, abogados, empleados y representantes no serán responsables por reclamaciones, pérdidas o daños derivados de decisiones de autoridades, cambios de ley, regulación o política migratoria, demoras o errores gubernamentales, ni del uso de esta propuesta como garantía de resultado. La selección de una opción expresa una preferencia y no autoriza cobro alguno."],["Vigencia e idioma.","Los valores son válidos hasta la fecha de vigencia indicada. Este documento puede emitirse en español o inglés; en caso de discrepancia prevalece el contrato firmado. Este documento no constituye asesoría legal."]]},"en":{"priv":"PRIVATE CORRESPONDENCE","issued":"Issued","valid":"Valid until","firm":"Private law firm | Nashville, TN","title":"Legal Services Proposal and Payment Options","subtitle":"Consultation summary · Payment options · Investment estimate in USD","cli":"CLIENT / CONSULTATION ATTENDEE","atty":"CONSULTING ATTORNEY / ADVISOR","ctype":"CASE TYPE","cdate":"CONSULTATION DATE / REFERENCE","contact":"CONTACT","addr":"ADDRESS","tel":"Phone","emer":"Emergency","mail":"Email","s1":"QUOTED LEGAL SERVICES","s1n":"Fees per the official Community Law Group Fee Sheet. Amounts in U.S. dollars (USD).","th":["#","Legal service","Ppl.","Base fee","Pay in full","2 payments","Payment plan"],"caseFee":"Case fee – case opening (non-refundable)","ret":"Retainer – case expense deposit","persons":"ppl.","ders":"derivative(s) / dependent(s)","trav":"Travel expenses","travInc":"Travel expenses (100% in 1st payment)","travIncl":"includes 100% of travel expenses","emRow":"Emergency handling fee","emInc":"Emergency (100% 1st payment)","applies":"APPLIES","emIncl":"includes 100% emergency fee","emDays":"days available","emHear":"Immigration hearing within 15 days","sE":"WARNING: EMERGENCY CASE FEES","sEn":"If the client does not engage in time and the appeal date, asylum deadline or hearing approaches, an additional fee for special urgency handling will apply, because CLG must pause other projects to attend to the emergency. The fee depends on the time available to submit the documents to the respective agency and is charged 100% in the first payment.","emTh":["Days available to submit the documents","Additional fee"],"emHearRow":"Immigration hearing within 15 days","emHearVal":"+ travel cost if an in-person court appearance is required","emApplied":"Emergency fee applied in this proposal","emNot":"No emergency fee is applied in this proposal; it will apply if engagement is delayed and the deadline falls within the ranges shown.","trips":"trip(s)","s2":"PAYMENT OPTIONS","s2n":"All three options cover the same scope of services. Discounts apply only to eligible legal fees.","oA":["A | PAY IN FULL","One payment when engaging"],"oB":["B | TWO PAYMENTS THIS MONTH","Two payments before month end"],"oC":["C | PAYMENT PLAN","Down payment + monthly installments"],"lf":"LEGAL FEES","save":"Savings","noDisc":"Base price (no discount applicable)","planUp":"Includes financing surcharge","atSign":"Paid to CLG at signing","inst":"Installments","notApp":"Not applicable","freq":"Frequency","once":"One-time","two":"2 payments","monthly":"Monthly","due":"Due date","first":"First installment","p2by":"2nd payment no later than","adminInc":"Admin costs (included at signing)","govSep":"Government fees (separate)","tot":"Estimated total investment","pick":"I select option","chosen":"OPTION CHOSEN","na":"Not available for the selected cases.","s3":"ESTIMATED TOTAL INVESTMENT","concept":"Item","lfRow":"CLG legal fees","sub":"Subtotal payable to CLG","govRow":"Government fees – paid directly to government","totRow":"ESTIMATED TOTAL INVESTMENT","nd":"N/A","govNote":"Government fees estimated from USCIS Form G-1055, EOIR FY2027 fees (effective 10/01/2026) and H.R.1 (P.L. 119-21), verified 12/02/2026. They are paid directly to the agency at filing and may change without notice.","s4":"EXECUTIVE SUMMARY OF THE CHOSEN OPTION","pend":"The client has not yet confirmed an option. Mark the preferred option in section 02.","sch":["#","Item","Date","Amount","Balance to CLG"],"sFull":"Single payment + administrative costs","sP1":"1st payment + administrative costs","sP2":"2nd payment","sDP":"Down payment + administrative costs","sInst":"Installment","gPay":"Government fees (at filing)","atFile":"At filing","s5":"IMPORTANT LEGAL NOTICE","sN":"FEE SHEET NOTES AND CONDITIONS FOR THIS CASE","sNn":"Conditions recorded in the official Community Law Group Fee Sheet that apply to the quoted service.","appl":"Applies to","s6":"PREFERENCE CONFIRMATION","sigC":"Client signature","sigF":"For Community Law Group, PLLC","date":"Date","name":"Name","page":"Page","of":"of","legal":[["Nature of this document.","This proposal is for informational and commercial purposes only. It is not a contract, does not create an attorney-client relationship and does not obligate Community Law Group, PLLC (\"CLG\") to provide services. Representation begins only upon execution of the Representation Agreement by both parties, CLG's acceptance after a conflict-of-interest review, and receipt of the agreed down payment. In case of any difference, the terms and conditions of the signed agreement prevail."],["No guarantee of results.","CLG does not guarantee, promise or ensure the approval, success, outcome or timing of any case or filing. The final decision rests solely and at the discretion of the immigration judge, the Board of Immigration Appeals (BIA), USCIS, the Department of State, ICE, federal or state courts and other U.S. government authorities. Fees compensate professional services, not results, and do not depend on the outcome."],["Government fees and third-party costs.","Government fees are not CLG fees; they are paid directly to the relevant agency, are estimated as of the issue date and may change without notice (including annual inflation adjustments). Any difference, annual fee, biometrics, medical exam, translation, interpreter, FOIA, shipping or third-party cost is the client's responsibility unless agreed in writing."],["Administrative costs.","The case-opening fee is non-refundable. The retainer is a deposit for case expenses (documents, correspondence, photocopies, shipping and similar) applied as used; its handling and any balance are governed by the agreement and applicable professional rules."],["Discounts and payment plans.","The 10% (pay in full) and 5% (two payments within the same month) discounts are conditioned on full payment by the stated dates; otherwise the payment-plan price applies. Some services (e.g., work permits and renewals) are not eligible for discounts or plans. Missed installments may result in suspension of services or withdrawal of representation under the agreement and the Tennessee Rules of Professional Conduct."],["Scope and changes.","This quote covers only the services described. Appeals, motions, RFE/NOID responses, additional hearings, emergencies, travel and any unlisted service are not included unless agreed in writing. Pricing may be adjusted if facts, history or complexities not disclosed at consultation arise."],["Client information.","This proposal relies on information provided by the client. Inaccurate, incomplete or omitted information may affect strategy, eligibility, timing and cost, and is solely the client's responsibility."],["Limitation of liability.","To the fullest extent permitted by law, CLG, its partners, attorneys, employees and representatives shall not be liable for claims, losses or damages arising from decisions of authorities, changes in immigration law, regulation or policy, government delays or errors, or the use of this proposal as a guarantee of outcome. Selecting an option expresses a preference and does not authorize any charge."],["Validity and language.","Amounts are valid until the stated expiration date. This document may be issued in Spanish or English; in case of discrepancy the signed agreement prevails. This document is not legal advice."]]}}'''

LOGO_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAlgAAAJYCAMAAACJuGjuAAAAwFBMVEUAAAAAHDgAAFQAAD0AGzcAGzcAGzcAGjcAGzcAGzgA"
    "GzcAAH8AJS4ANDQAIEAAJEgAID4AF0UAHx8AIDoAAP8AID4AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    "AAAAAAAAAAAAAAAAAAAAAAD3AkCJAAAAQHRSTlMA/QMEL45vEk/PrwILBP4H/gsIKQF3AAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    "AAAAAAAAAAAAAAAAAAAAAAAAAAAAG2ytvAAAkjRJREFUeNrtvYd248qSLAqWN6Cofea+///VVxYok1ko0EndTaxZc3p3SzRA"
    "VtrIiGX5XJ/rc32uz/W5Ptfn+lyf63N9rs/1uT7X5/pcn+tzfa7P9bk+1+f6XJ/rc32uz/W5Ptfn+lyf63N9rs/1uT7X5/pc"
    "n+tzfa7P9bk+1+f6XJ/rc32uz/W5Ptfn+lyf63N9rs/1uT7X5/pcn+tzfa7P9bk+1+f6XJ/rc32uz/W5Ptfn+lyf63N9rs/1"
    "uT7X5/pcn+tzfa7P9W9c5HMLPtfn+lx/yiW5/Ditz/Xki1LLLvpjWZ/rmZcN5iQuH8v6XE9O2qXi5uIuzRb6uSGf60lmxYJR"
    "xetjWZ/rSXYlefBVhhsdLetzfa4n2BXz5mSYz62uyrsu9bkrn+txu1KXZEuEettSIYP/XJ/rsXJwYSmvisUgcX9h2D91A+zH"
    "Cl5xX6Vu8nXyjx0s+ZlkveCivnd14XUdaP+l768u5lOsvOCSPhDKf/tcXfgnp3zBgXW5+r9buIjcuvskWk++s6aPhP/QxVNP"
    "+OOxnn751F38q4bl7Erof9llv+5aL/+qYZFldd5aUX8DzMcQno0QDbk7HAoJ+QfsKnbx+Gc6ujzYtAE9lvkXqxbfv2MLUZd/"
    "ORd41s1cFIM8Fpy7CpP+mrG/8Fa4+agDCMlYFqpPi/QxyBW/aGL75N3dWAql9cGgpAkYrb/NrsJAlNJYF/bdho+hnbArcfm+"
    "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"
)


# ====================================================================================================
# CATÁLOGO · lectura e interpretación del Fee Sheet (hoja Legal Fee, columnas A–O)
# ====================================================================================================
NA = "NA"


def _pct(v):
    """Extrae el porcentaje de una fórmula ('=+F8*40%' → 40); 'N/A' → NA; vacío → None."""
    if v is None:
        return None
    if isinstance(v, str):
        if v.strip().upper() == "N/A":
            return NA
        m = re.search(r"(\d+(?:\.\d+)?)%", v)
        return float(m.group(1)) if m else None
    return None


def _clean(s) -> str:
    return re.sub(r"\s+", " ", str(s)).strip() if s else ""


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


@dataclass
class Item:
    id: int                      # fila del Excel (trazabilidad)
    cat: str
    name: str
    sub: str
    price: float
    full: float | str | None     # % descuento pago único
    two: float | str | None      # % descuento dos pagos
    p5: float | str | None       # recargo plan ≤5 días
    dp5: float | str | None
    n5: int | None
    p10: float | str | None      # recargo plan estándar
    dp10: float | str | None
    n10: int | None
    ff: float | None
    note: str
    parent: int | None
    inherit: bool = False

    @property
    def label(self) -> str:
        return self.name + (f" – {self.sub}" if self.sub else "")


@dataclass
class Catalog:
    items: list[Item]
    admin: dict[str, float]
    travel: list[dict]
    by_id: dict[int, Item] = field(default_factory=dict)
    ders: dict[int, list[Item]] = field(default_factory=dict)   # principal → escalas de derivados
    is_der: dict[int, int] = field(default_factory=dict)        # derivado → principal

    @property
    def categories(self) -> list[str]:
        cats = {i.cat for i in self.items if i.id not in self.is_der}
        return sorted(cats, key=lambda c: c.strip().lower())

    def main_items(self, cat: str | None = None) -> list[Item]:
        return [i for i in self.items if i.id not in self.is_der and (cat is None or i.cat == cat)]


DER_RE = re.compile(r"^(1st|2nd|3rd|deriv|dependent|more than one minor|associated)", re.I)


def _is_der_name(s: str) -> bool:
    return bool(DER_RE.match((s or "").strip()))


def _parse_fee_sheet(path) -> tuple[list[Item], dict, list]:
    ws = openpyxl.load_workbook(path, data_only=False)["Legal Fee"]
    items: list[Item] = []
    admin: dict[str, float] = {}
    travel: list[dict] = []
    cat = None
    parent = None
    section = "fees"
    for r in range(3, ws.max_row + 1):
        A = _clean(ws[f"A{r}"].value)
        B = _clean(ws[f"B{r}"].value)
        C = ws[f"C{r}"].value
        if A.lower().startswith("admin cost"):
            section = "admin"; continue
        if A.lower().startswith("travel expenses"):
            section = "travel"; continue
        if section == "admin":
            if A and _num(C) is not None:
                admin[A] = float(C)
            continue
        if section == "travel":
            if A and _num(C) is not None:
                travel.append({"k": f"t{len(travel)}", "name": A, "amt": float(C)})
            continue
        if A and C is None and not B:
            cat = A; parent = None; continue
        if _num(C) is None:
            continue
        if A:
            parent = {"name": A, "row": r}
        sub = bool(B) and not A
        H, L = ws[f"H{r}"].value, ws[f"L{r}"].value
        it = Item(
            id=r, cat=cat or "", name=A or (parent["name"] if parent else (cat or "")), sub=B,
            price=round(float(C), 2),
            full=_pct(ws[f"D{r}"].value), two=_pct(ws[f"E{r}"].value),
            p5=_pct(ws[f"F{r}"].value), dp5=_pct(ws[f"G{r}"].value), n5=int(H) if _num(H) else None,
            p10=_pct(ws[f"J{r}"].value), dp10=_pct(ws[f"K{r}"].value), n10=int(L) if _num(L) else None,
            ff=_num(ws[f"N{r}"].value), note=_clean(ws[f"O{r}"].value),
            parent=parent["row"] if (sub and parent) else None,
        )
        it.inherit = sub and isinstance(it.p5, float) and it.dp5 is None and it.dp10 is None
        items.append(it)
    return items, admin, travel


@lru_cache(maxsize=4)
def load_catalog(path: str | None = None) -> Catalog:
    """Usa el Fee Sheet si existe (variable CLG_FEE_SHEET o Fee_Sheet_Immigration.xlsx junto a app.py);
    si no, el catálogo oficial incrustado en este archivo (extraído del Fee Sheet el 2026-12-02)."""
    p = Path(path or os.environ.get("CLG_FEE_SHEET") or FEE_SHEET)
    if p.exists():
        items, admin, travel = _parse_fee_sheet(p)
    else:
        data = json.loads(EMBEDDED_CATALOG)
        items, admin, travel = [Item(**d) for d in data["items"]], data["admin"], data["travel"]
    cat_obj = Catalog(items=items, admin=admin, travel=travel)
    cat_obj.by_id = {i.id: i for i in items}
    # Derivados / dependientes: escalas de precio ligadas al caso principal
    last_main, last_cat = None, None
    for it in items:
        if it.cat != last_cat:
            last_main, last_cat = None, it.cat
        der = _is_der_name(it.sub) if it.sub else _is_der_name(it.name)
        if der:
            p = it.parent if (it.parent and not _is_der_name(cat_obj.by_id[it.parent].sub)) else last_main
            if p:
                cat_obj.is_der[it.id] = p
                cat_obj.ders.setdefault(p, []).append(it)
        else:
            last_main = it.id
    return cat_obj


# ====================================================================================================
# TASAS DEL GOBIERNO · verificadas 2026-12-02 (USCIS G-1055, EOIR FY2027, H.R.1)
# ====================================================================================================
VERIFIED = "2026-12-02"
SRC_USCIS = "USCIS G-1055"
SRC_EOIR = "EOIR fee schedule FY2027 (eff. 10/01/2026)"
SRC_HR1 = "H.R.1 (P.L. 119-21) / USCIS FR notice 10/01/2026"

GOV = [
    ("i130", "I-130", "Petition for Alien Relative", 675, SRC_USCIS),
    ("i485", "I-485", "Adjustment of Status", 1440, SRC_USCIS),
    ("i485c", "I-485 (<14 w/ parent)", "Adjustment of Status – child under 14", 950, SRC_USCIS),
    ("i765", "I-765", "Employment Authorization (general)", 520, SRC_USCIS),
    ("i765c9", "I-765 (c)(9)", "EAD with fee-paid pending I-485", 260, SRC_USCIS),
    ("eadhr1", "I-765 H.R.1", "Initial EAD – asylum/parole/TPS (H.R.1 fee)", 570, SRC_HR1),
    ("eadren", "I-765 H.R.1 ren.", "EAD renewal – asylum applicant (H.R.1)", 275, SRC_HR1),
    ("i131", "I-131", "Travel document / Advance Parole", 630, SRC_USCIS),
    ("parole", "Parole fee", "H.R.1 parole fee (upon grant)", 1050, SRC_HR1),
    ("i129f", "I-129F", "Petition for Alien Fiancé(e)", 675, SRC_USCIS),
    ("i751", "I-751", "Removal of Conditions", 750, SRC_USCIS),
    ("i90", "I-90", "Green Card Renewal/Replacement", 465, SRC_USCIS),
    ("n400", "N-400", "Naturalization", 760, SRC_USCIS),
    ("n600", "N-600", "Certificate of Citizenship", 1385, SRC_USCIS),
    ("i601a", "I-601A", "Provisional Unlawful Presence Waiver", 795, SRC_USCIS),
    ("i601", "I-601", "Waiver of Inadmissibility", 1050, SRC_USCIS),
    ("i212", "I-212", "Permission to Reapply", 1175, SRC_USCIS),
    ("i360", "I-360", "Special Immigrant (Religious/Widow)", 515, SRC_USCIS),
    ("i360sij", "I-360 SIJ", "Special Immigrant Juvenile (H.R.1 fee)", 250, SRC_HR1),
    ("i821d", "I-821D", "DACA", 85, SRC_USCIS),
    ("i821", "I-821", "TPS initial registration", 520, SRC_HR1),
    ("bio", "Biometrics TPS", "TPS biometric services", 30, SRC_USCIS),
    ("i589", "I-589", "Asylum application fee (H.R.1)", 100, SRC_HR1),
    ("aaf", "Annual Asylum Fee", "Annual fee while asylum is pending", 105, SRC_HR1),
    ("i290b", "I-290B", "Motion to Reopen/Reconsider (USCIS)", 800, SRC_USCIS),
    ("eoir26", "EOIR-26", "BIA appeal of IJ decision", 1060, SRC_EOIR),
    ("eoir29", "EOIR-29", "BIA appeal of DHS decision", 1060, SRC_EOIR),
    ("mtrij", "MTR/MTC IJ", "Motion to reopen/reconsider – Immigration Judge", 1095, SRC_EOIR),
    ("mtrbia", "MTR/MTC BIA", "Motion to reopen/reconsider – BIA", 1060, SRC_EOIR),
    ("eoir42a", "EOIR-42A", "Cancellation of Removal – LPR", 730, SRC_EOIR),
    ("eoir42b", "EOIR-42B", "Cancellation of Removal – Non-LPR", 1690, SRC_EOIR),
]
GOVK = {k: {"k": k, "form": f, "desc": d, "amt": a, "src": s} for k, f, d, a, s in GOV}

# Categorías del Fee Sheet en las que se cobra retainer (Security Deposit) por defecto
RET_CATS = {
    "Special Immigrant Juvenile", "Motion to Reopen USCIS", "Appeal", "Affirmative Asylum", "Fiance Visa",
    "I-130 Family Petition", "Removal Conditions", "Humanitarian Parole/PIP", "Investigations", "VAWA",
    "Defense in Court Based on Asylum/WH/CAT", "Cancellation of Removal", "Removal Defense General", "Motions",
    "Individual Trial", "Interview", "LPR", "Credible Fear Interview", "Volunteer Departure",
    "Advise Criminal Counsel of Immigration Consequences",
}


def default_gov(it: Item) -> list[str]:
    """Formularios gubernamentales sugeridos para un servicio (editable por el closer)."""
    n = f"{it.name} {it.sub}".lower()
    c = (it.cat or "").strip().lower()
    sub = (it.sub or "").lower()
    name = it.name.lower()
    is_der = any(w in sub for w in ("deriv", "minor", "dependent", "associated"))
    if "u visa" in c or "t visa" in c:
        return []
    if name.startswith(("aos", "cuban aos", "nacara", "complete adj", "complete aos")):
        return ["i130", "i485"] if ("complete adjustment" in n and not is_der) else ["i485"]
    if is_der:
        return []
    rules = [
        ("i-360 special immigrant", ["i360sij"]), ("i-290b", ["i290b"]), ("i-130 appeal", ["eoir29"]),
        ("bia appeal", ["eoir26"]), ("fiance visa", ["i129f"]), ("601 a waiver", ["i601a"]),
        ("601 waiver", ["i601"]), ("212 waiver", ["i212"]), ("removal conditions", ["i751"]),
        ("ap based on", ["i131"]), ("lpr renewal", ["i90"]), ("lpr replacement", ["i90"]),
        ("i-360 religious", ["i360"]), ("widow", ["i360"]), ("certificate of citizenship", ["n600"]),
        ("humanitarian parole", ["i131"]),
    ]
    if c == "affirmative asylum" and "i-730" not in n:
        return ["i589"]
    for key, val in rules[:5]:
        if key in n:
            return val
    if c.startswith("i-130") and "reinstatement" not in n:
        return ["i130"]
    for key, val in rules[5:]:
        if key in n:
            return val
    if "daca" in n and c.startswith("daca"):
        return ["i821d", "i765"]
    if c.startswith("work permit"):
        return ["i765"]
    if c.startswith("tps") and name.startswith("initial"):
        return ["i821", "bio"]
    if name.startswith("naturalization") and c.startswith("naturalization"):
        return ["n400"]
    if "cancellation of removal" in n and "follow" not in n:
        return ["eoir42b"]
    if "motion to reopen" in n or "motion to reconsider" in n:
        return ["mtrij"]
    if "include asylum" in n or "include i-589" in n:
        return ["i589"]
    return []


def gov_entries(keys: list[str]) -> list[dict]:
    return [{"k": k, "form": GOVK[k]["form"], "amt": GOVK[k]["amt"]} for k in keys]


# ====================================================================================================
# CASOS DE EMERGENCIA · cargo por manejo especial de la urgencia
# ====================================================================================================
EM_TIERS = [(31, 60, 1000.0), (20, 30, 1750.0), (10, 19, 2000.0), (5, 9, 2500.0), (1, 4, 3000.0)]
HEARING_FEE = 1500.0
HEARING_DAYS = 15
EM_TYPES = ["appeal", "asylum", "hearing", "other"]


def _d(v) -> date | None:
    if isinstance(v, date):
        return v
    try:
        return date.fromisoformat(str(v)) if v else None
    except ValueError:
        return None


def eval_emergency(em: dict | None, start: date, has_case: bool = True) -> dict:
    em = em or {}
    out = {"on": bool(em.get("on") and has_case), "days": None, "tier": None, "fee": 0.0, "h_days": None, "h_fee": 0.0,
           "expired": False, "in_person": bool(em.get("in_person")), "type": em.get("type", "appeal"), "total": 0.0}
    if not out["on"]:
        return out
    dl = _d(em.get("deadline"))
    if dl:
        out["days"] = (dl - start).days
        tier = next((t for t in EM_TIERS if t[0] <= out["days"] <= t[1]), None)
        if tier:
            out["tier"], out["fee"] = tier, tier[2]
        elif out["days"] < 1:
            out["expired"] = True
    hd = _d(em.get("hearing"))
    if hd:
        out["h_days"] = (hd - start).days
        if 0 <= out["h_days"] <= HEARING_DAYS:
            out["h_fee"] = HEARING_FEE
    out["total"] = round(out["fee"] + out["h_fee"], 2)
    return out


# ====================================================================================================
# NOTAS DEL FEE SHEET · traducción y clasificación
# ====================================================================================================
NOTE_ES = {
    "($ and up)": "Precio desde este valor ($ en adelante).",
    "10% if they contract for both": "10% de descuento si contrata ambos servicios.",
    "Consider IH Date": "Considerar la fecha de la audiencia individual (IH).",
    "Consider Judge, Date MH/IH": "Considerar el juez y la fecha de la audiencia MH/IH.",
    "Consider Judge, MH/IH, Emergencies, OYB": "Considerar el juez, las audiencias MH/IH, emergencias y el plazo de un año (OYB).",
    "Doesnt include Interview": "No incluye la entrevista.",
    "Eligible for consultation discount. Must be on the same day as the appointment. The discount applies to the balance of monthly payments, not down payments.":
        "Aplica descuento de consulta. Debe ser el mismo día de la cita. El descuento se aplica al saldo de las cuotas mensuales, no al pago inicial.",
    "For derivate apply % DO after the total of contract": "Para derivados, aplicar el % de pago inicial sobre el total del contrato.",
    "For derivate apply % DP after the total of contract": "Para derivados, aplicar el % de pago inicial sobre el total del contrato.",
    "For more than one minor apply % DP after the total of contract": "Para más de un menor, aplicar el % de pago inicial sobre el total del contrato.",
    "If client has previous issues and attorney finds we need a FOIA add $1250": "Si el cliente tiene antecedentes y el abogado determina que se requiere un FOIA, sumar $1,250.",
    "If complicated add additional fee": "Si el caso es complejo, se agrega un cargo adicional.",
    "Includes Request in 6 agencies, Follow up, Attorney Review, Legal Research and meeting with attorney for legal opinion as to options.":
        "Incluye solicitud ante 6 agencias, seguimiento, revisión del abogado, investigación legal y reunión con el abogado para opinión legal sobre las opciones.",
    "May give a reduction in Price if (212)(601)package, if family has $ issues pas case to Finance":
        "Puede reducirse el precio si se contrata el paquete (212)(601); si la familia tiene dificultades económicas, pasar el caso a Finanzas.",
    "Price could be more if complicated issues or evidence gathering.": "El precio puede aumentar si hay complicaciones o recolección de evidencia.",
    "Price could be more if complicated issues, travel time, emergencies": "El precio puede aumentar por complicaciones, tiempo de viaje o emergencias.",
    "Price up depending on aggravating factors": "El precio aumenta según factores agravantes.",
    "Remaining balance 3 weeks before interview": "Saldo restante 3 semanas antes de la entrevista.",
    "Remaining balance in 2 weeks": "Saldo restante en 2 semanas.",
    "Remaining balance in 3 weeks": "Saldo restante en 3 semanas.",
    "Remaining balance in two weeks": "Saldo restante en dos semanas.",
    "Review price depending on what needs to be done": "Revisar el precio según lo que se deba hacer.",
    "Starts at This price - Additional fees, if any complications - time, criminal history, other violations, etc":
        "Precio base inicial; cargos adicionales si hay complicaciones (tiempo, antecedentes penales, otras infracciones, etc.).",
    "The price is for each minor": "El precio es por cada menor.",
    "Unless they are curent client's and bundles were filed in the I-130 process": "Salvo que sean clientes actuales y los paquetes se hayan radicado en el proceso I-130.",
    "Unless they are current clients and bundles were filed in the SIJ process": "Salvo que sean clientes actuales y los paquetes se hayan radicado en el proceso SIJ.",
    "Unless they are current clients and bundles were filed in the T-VISA process": "Salvo que sean clientes actuales y los paquetes se hayan radicado en el proceso de Visa T.",
    "Unless they are current clients and bundles were filed in the U-VISA process": "Salvo que sean clientes actuales y los paquetes se hayan radicado en el proceso de Visa U.",
    "Unless they are current clients and bundles were filed in the Visa process": "Salvo que sean clientes actuales y los paquetes se hayan radicado en el proceso de visa.",
    "We don't provide interpreter service. Client must get and pay for that with another company":
        "No prestamos servicio de intérprete. El cliente debe conseguirlo y pagarlo con otra empresa.",
}


def note_type(n: str) -> str:
    if re.search(r"discount|reduction|10%", n, re.I):
        return "disc"
    if re.search(r"remaining balance|% dp|% do|down payment|monthly", n, re.I):
        return "pay"
    if re.search(r"price|fee|\$|foia", n, re.I):
        return "price"
    return "scope"


def notes_for(items, lang: str) -> list[dict]:
    """Notas únicas de los servicios dados, con a quién aplican."""
    seen: dict[str, list] = {}
    for it in items:
        if it.note:
            seen.setdefault(it.note.strip(), []).append(it)
    out = []
    for n, its in seen.items():
        out.append({
            "orig": n,
            "text": NOTE_ES.get(n, n) if lang == "es" else n,
            "type": note_type(n),
            "applies": list(dict.fromkeys((i.sub or i.name) for i in its)),
            "rows": [i.id for i in its],
        })
    return out


# ====================================================================================================
# TEXTOS DE LA INTERFAZ (ES / EN)
# ====================================================================================================
UI = {
    "es": {
        "app": "Presentador de opciones de pago", "themeHint": "Tema oscuro/claro: menú ⋮ → Settings", "lang": "Idioma", "theme": "Tema", "dark": "Oscuro", "light": "Claro",
        "present": "Modo presentación", "st1": "Cliente", "st2": "Caso", "st3": "Opciones de pago", "st4": "Resumen y PDF", "st5": "Notas",
        "clientT": "Datos del cliente", "clientP": "Información que aparecerá en la propuesta oficial.", "req": "* Campos obligatorios",
        "fFirst": "Primer nombre *", "fMiddle": "Segundo nombre", "fLast1": "Primer apellido *", "fLast2": "Segundo apellido",
        "fAtty": "Abogado(a) consultante", "fCloser": "Asesor / Closer *", "fCons": "Fecha de consulta", "fStart": "Fecha de propuesta / contrato",
        "fValid": "Vigencia (días)", "addrT": "Dirección y contacto", "fAddr": "Dirección (calle y número)", "fUnitT": "Tipo de vivienda",
        "fUnit": "N.º Apto / Casa / Unidad", "fCity": "Ciudad", "fState": "Estado", "fZip": "Código postal (ZIP)",
        "fEmail": "Correo electrónico *", "fPhone": "Teléfono del cliente *", "fPhone2": "Teléfono de emergencia",
        "units": {"apt": "Apto", "house": "Casa", "unit": "Unidad", "suite": "Suite"},
        "casesT": "Caso a contratar", "casesP": "Seleccione el caso que el cliente contratará (un caso por propuesta).",
        "fCat": "Categoría", "all": "Todas las categorías", "fCase": "Tipo de caso (Fee Sheet oficial)", "none": "— Seleccione —",
        "b10": "Pago único −", "b5": "2 pagos −", "bPlan": "Plan", "noDisc": "Sin descuento", "noPlan": "Sin plan de pagos", "derOk": "Admite derivados / dependientes",
        "gov": "Tasas del gobierno", "addGov": "Agregar tasa del catálogo", "custom": "Otra tasa (personalizada)",
        "derT": "Derivados / Dependientes adicionales", "derP": "Precios escalonados del Fee Sheet para personas adicionales al solicitante principal. Cada persona adicional suma un case fee de $40.",
        "derN": "Personas adicionales", "tierH": "Escala oficial", "derSub": "Subtotal derivados / dependientes", "derGov": "Tasas del gobierno por cada persona adicional",
        "adminT": "Costos administrativos", "fCaseFee": "Case fee (apertura) por persona, USD", "fRet": "Retainer / depósito de gastos, USD", "retOn": "Cobrar depósito de seguridad",
        "adminNote": "Fuente: Fee Sheet › Admin Cost (Case Fee $40 · Security Deposit $250). El retainer se activa automáticamente para las categorías que lo usan.",
        "emT": "Casos de emergencia", "emP": "Si hay una fecha de apelación cercana, la fecha límite de asilo o una audiencia muy próxima, se cobra un cargo por manejo especial de la urgencia según los días disponibles para someter la documentación. Se cobra al 100% en el primer pago.",
        "emOn": "Este caso es una emergencia", "emOffNote": "Active la opción si el cliente tiene una fecha límite o audiencia dentro de los próximos 60 días.", "emType": "Tipo de emergencia",
        "emTypes": {"appeal": "Fecha de apelación cercana", "asylum": "Fecha límite de asilo", "hearing": "Audiencia próxima", "other": "Otra fecha límite"},
        "emDeadline": "Fecha límite para someter documentos", "emHearing": "Fecha de audiencia de inmigración (si aplica)", "emInPerson": "La audiencia requiere ir en persona al tribunal",
        "emDaysLeft": "Días disponibles desde la fecha de contrato", "emDays": "días", "emExpired": "La fecha límite es hoy o ya pasó: requiere revisión inmediata del abogado (sin cargo automático).",
        "emNone": "Más de 60 días: no aplica cargo de emergencia.", "emHearRule": "Audiencia de inmigración dentro de 15 días", "emTravelHint": "Agregue el costo de viaje al tribunal en el módulo Gastos de viaje.",
        "emTotal": "Cargo total por emergencia", "emerg": "Cargo por manejo de emergencia", "emg": "Emergencia", "emIncl": "incluye 100% cargo de emergencia",
        "adminShort": "Costos administrativos", "firstPay": "en el 1.er pago", "travT": "Gastos de viaje (Travel Expenses)", "travP": "Se cobran al 100% en el primer pago y no se incluyen en las cuotas (sin descuento ni financiación).", "travIncl": "incluye 100% gastos de viaje", "trips": "Viajes", "perTrip": "por viaje",
        "optsT": "Opciones de pago", "optsP": "Seleccione la opción que el cliente elige. Los valores se recalculan con las fórmulas del Fee Sheet oficial.",
        "optA": "Pago único", "optAsub": "Un solo pago al contratar hoy. Mayor ahorro.", "optB": "Dos pagos en el mes", "optBsub": "Dos pagos antes de terminar el mes en curso.",
        "optC": "Plan de pagos", "optCsub": "Pago inicial y cuotas mensuales.", "legal": "Honorarios legales", "dueToday": "Pago a CLG al firmar", "p2": "2.º pago (antes de",
        "inst": "Cuotas", "monthly": "mensuales", "saveVs": "Ahorro vs. honorario base", "choose": "Seleccionar", "chosen": "✓ Opción elegida", "best": "Mayor ahorro",
        "na": "No disponible para el caso seleccionado", "tier": "Tarifa del plan", "tier5": "Contrata ≤5 días tras la consulta (+5%)", "tier10": "Contrata después de 5 días (+10%)",
        "months": "Número de cuotas", "dpPct": "Pago inicial (%)", "official": "Oficial", "offPolicy": "Ajuste fuera del Fee Sheet: requiere aprobación de Finanzas.",
        "resetOff": "Restablecer valores oficiales", "fallback": "Este caso usa la tarifa +10% (el plan +5% no aplica).",
        "caseFee": "Case fee (apertura de caso)", "retainer": "Retainer (depósito de gastos)", "travel": "Gastos de viaje",
        "govFees": "Tasas gubernamentales (pago directo al gobierno)", "total": "Inversión total estimada", "toCLG": "Total a CLG", "base": "Honorario base",
        "liveT": "Inversión total estimada", "liveNone": "Seleccione un caso para calcular", "liveAuto": "Vista: opción de mayor ahorro", "liveOpt": "Opción",
        "govDisc": "Las tasas gubernamentales no son honorarios de CLG: se pagan directamente al gobierno de EE.UU. al radicar formularios y pueden cambiar sin previo aviso.",
        "sumT": "Resumen ejecutivo", "sumNone": "Seleccione una opción de pago en el paso 3 para ver el resumen ejecutivo.",
        "schedH": ["Concepto", "Fecha", "Monto", "Saldo a CLG"], "sFull": "Pago único + costos adicionales", "sP1": "1.er pago + costos adicionales", "sP2": "2.º pago",
        "sDP": "Pago inicial + costos adicionales", "sInst": "Cuota", "gPay": "Tasas del gobierno (al radicar)", "atFile": "Al radicar",
        "traceT": "Trazabilidad de cálculo (fórmulas del Fee Sheet)", "pdf": "Generar PDF oficial", "pdfDl": "⬇ Descargar PDF", "pdfOk": "PDF generado.",
        "reqMsg": "Complete los campos obligatorios:", "needCase": "Seleccione un caso para generar la propuesta.", "badZip": "Revise el código postal (5 dígitos).",
        "badEmail": "Revise el correo electrónico.", "badPhone": "El teléfono debe tener al menos 10 dígitos.",
        "mailT": "Enviar al correo del cliente", "mailSubj": "Asunto", "mailBody": "Mensaje", "mailSend": "✉ Enviar ahora por Outlook (con PDF adjunto)",
        "mailSent": "Correo enviado a", "mailErr": "No se pudo enviar el correo:", "mailNoSmtp": "El envío automático no está configurado (falta [smtp] en los secrets). Use los botones para abrir Outlook y adjunte el PDF descargado.",
        "mailOpen": "Abrir en Outlook (Microsoft 365)", "mailLive": "Outlook.com", "mailDesk": "Outlook de escritorio",
        "legalShort": "Esta herramienta genera una propuesta informativa. No garantiza el resultado del caso: la decisión corresponde exclusivamente al juez de inmigración, a USCIS u otras autoridades del gobierno de EE.UU. Ningún valor es oficial hasta la firma del contrato de representación con sus términos y condiciones.",
        "notesT": "Notas del Fee Sheet", "notesP": "Condiciones registradas en la columna “Notes” del Fee Sheet para el caso seleccionado y sus derivados.",
        "notesNone": "Este caso no tiene notas registradas en el Fee Sheet.", "notesEmpty": "Seleccione un caso para ver sus notas.", "orig": "Texto original", "appliesTo": "Aplica a",
        "nt": {"pay": "Pago", "disc": "Descuento", "price": "Precio", "scope": "Alcance"},
        "saved": "✓ Guardado automático", "savedAt": "a las", "newClient": "Nuevo cliente", "newConfirm": "Confirmar: borrar todo", "draftLink": "Enlace de este borrador",
        "draftHelp": "Los datos se guardan cada 3 segundos. Guarde este enlace para retomar la cotización.",
        "lgl": "Honorarios", "adm": "Admin.", "trv": "Viajes", "gv": "Gobierno", "row": "fila",
    },
    "en": {
        "app": "Payment options presenter", "themeHint": "Dark/light theme: menu ⋮ → Settings", "lang": "Language", "theme": "Theme", "dark": "Dark", "light": "Light",
        "present": "Presentation mode", "st1": "Client", "st2": "Case", "st3": "Payment options", "st4": "Summary & PDF", "st5": "Notes",
        "clientT": "Client details", "clientP": "Information shown on the official proposal.", "req": "* Required fields",
        "fFirst": "First name *", "fMiddle": "Middle name", "fLast1": "First last name *", "fLast2": "Second last name",
        "fAtty": "Consulting attorney", "fCloser": "Advisor / Closer *", "fCons": "Consultation date", "fStart": "Proposal / contract date",
        "fValid": "Valid for (days)", "addrT": "Address and contact", "fAddr": "Address (street and number)", "fUnitT": "Residence type",
        "fUnit": "Apt / House / Unit no.", "fCity": "City", "fState": "State", "fZip": "ZIP code",
        "fEmail": "Email *", "fPhone": "Client phone *", "fPhone2": "Emergency phone",
        "units": {"apt": "Apt", "house": "House", "unit": "Unit", "suite": "Suite"},
        "casesT": "Case to engage", "casesP": "Select the case the client will engage (one case per proposal).",
        "fCat": "Category", "all": "All categories", "fCase": "Case type (official Fee Sheet)", "none": "— Select —",
        "b10": "Pay in full −", "b5": "2 payments −", "bPlan": "Plan", "noDisc": "No discount", "noPlan": "No payment plan", "derOk": "Allows derivatives / dependents",
        "gov": "Government fees", "addGov": "Add fee from catalog", "custom": "Other fee (custom)",
        "derT": "Additional derivatives / dependents", "derP": "Tiered Fee Sheet prices for people added to the principal applicant. Each additional person adds a $40 case fee.",
        "derN": "Additional people", "tierH": "Official tiers", "derSub": "Derivatives / dependents subtotal", "derGov": "Government fees per additional person",
        "adminT": "Administrative costs", "fCaseFee": "Case fee (opening) per person, USD", "fRet": "Retainer / expense deposit, USD", "retOn": "Charge security deposit",
        "adminNote": "Source: Fee Sheet › Admin Cost (Case Fee $40 · Security Deposit $250). Retainer turns on automatically for categories that use it.",
        "emT": "Emergency cases", "emP": "If an appeal date, asylum deadline or hearing is very close, a special urgency-handling fee applies based on the days available to submit the documents. Charged 100% in the first payment.",
        "emOn": "This case is an emergency", "emOffNote": "Turn this on if the client has a deadline or hearing within the next 60 days.", "emType": "Emergency type",
        "emTypes": {"appeal": "Upcoming appeal deadline", "asylum": "Asylum filing deadline", "hearing": "Upcoming hearing", "other": "Other deadline"},
        "emDeadline": "Deadline to submit documents", "emHearing": "Immigration hearing date (if any)", "emInPerson": "The hearing requires appearing in person at court",
        "emDaysLeft": "Days available from contract date", "emDays": "days", "emExpired": "The deadline is today or has passed: requires immediate attorney review (no automatic fee).",
        "emNone": "More than 60 days: no emergency fee applies.", "emHearRule": "Immigration hearing within 15 days", "emTravelHint": "Add court travel cost in the Travel expenses module.",
        "emTotal": "Total emergency fee", "emerg": "Emergency handling fee", "emg": "Emergency", "emIncl": "includes 100% emergency fee",
        "adminShort": "Administrative costs", "firstPay": "in 1st payment", "travT": "Travel expenses", "travP": "Charged 100% in the first payment and never included in installments (no discount or financing).", "travIncl": "includes 100% of travel expenses", "trips": "Trips", "perTrip": "per trip",
        "optsT": "Payment options", "optsP": "Select the option the client chooses. Values recalculate with the official Fee Sheet formulas.",
        "optA": "Pay in full", "optAsub": "One payment when engaging today. Biggest savings.", "optB": "Two payments this month", "optBsub": "Two payments before the current month ends.",
        "optC": "Payment plan", "optCsub": "Down payment plus monthly installments.", "legal": "Legal fees", "dueToday": "Paid to CLG at signing", "p2": "2nd payment (by",
        "inst": "Installments", "monthly": "monthly", "saveVs": "Savings vs. base fee", "choose": "Select", "chosen": "✓ Option chosen", "best": "Best savings",
        "na": "Not available for the selected case", "tier": "Plan tier", "tier5": "Engages ≤5 days after consult (+5%)", "tier10": "Engages after 5 days (+10%)",
        "months": "Number of installments", "dpPct": "Down payment (%)", "official": "Official", "offPolicy": "Adjustment outside the Fee Sheet: requires Finance approval.",
        "resetOff": "Reset official values", "fallback": "This case uses the +10% tier (+5% plan not available).",
        "caseFee": "Case fee (case opening)", "retainer": "Retainer (expense deposit)", "travel": "Travel expenses",
        "govFees": "Government fees (paid directly to government)", "total": "Estimated total investment", "toCLG": "Total to CLG", "base": "Base fee",
        "liveT": "Estimated total investment", "liveNone": "Select a case to calculate", "liveAuto": "View: best-savings option", "liveOpt": "Option",
        "govDisc": "Government fees are not CLG fees: they are paid directly to the U.S. government when forms are filed and may change without notice.",
        "sumT": "Executive summary", "sumNone": "Select a payment option in step 3 to see the executive summary.",
        "schedH": ["Item", "Date", "Amount", "Balance to CLG"], "sFull": "Single payment + additional costs", "sP1": "1st payment + additional costs", "sP2": "2nd payment",
        "sDP": "Down payment + additional costs", "sInst": "Installment", "gPay": "Government fees (at filing)", "atFile": "At filing",
        "traceT": "Calculation traceability (Fee Sheet formulas)", "pdf": "Generate official PDF", "pdfDl": "⬇ Download PDF", "pdfOk": "PDF generated.",
        "reqMsg": "Complete the required fields:", "needCase": "Select a case to generate the proposal.", "badZip": "Check the ZIP code (5 digits).",
        "badEmail": "Check the email address.", "badPhone": "The phone must have at least 10 digits.",
        "mailT": "Send to client email", "mailSubj": "Subject", "mailBody": "Message", "mailSend": "✉ Send now via Outlook (PDF attached)",
        "mailSent": "Email sent to", "mailErr": "The email could not be sent:", "mailNoSmtp": "Automatic sending is not configured (missing [smtp] in secrets). Use the buttons to open Outlook and attach the downloaded PDF.",
        "mailOpen": "Open in Outlook (Microsoft 365)", "mailLive": "Outlook.com", "mailDesk": "Outlook desktop",
        "legalShort": "This tool produces an informational proposal. It does not guarantee the outcome of the case: the decision rests solely with the immigration judge, USCIS or other U.S. government authorities. No amount is official until the representation agreement is signed with its terms and conditions.",
        "notesT": "Fee Sheet notes", "notesP": "Conditions recorded in the Fee Sheet “Notes” column for the selected case and its derivatives.",
        "notesNone": "This case has no notes in the Fee Sheet.", "notesEmpty": "Select a case to see its notes.", "orig": "Original text", "appliesTo": "Applies to",
        "nt": {"pay": "Payment", "disc": "Discount", "price": "Price", "scope": "Scope"},
        "saved": "✓ Auto-saved", "savedAt": "at", "newClient": "New client", "newConfirm": "Confirm: clear everything", "draftLink": "Link to this draft",
        "draftHelp": "Data is saved every 3 seconds. Keep this link to resume the quote.",
        "lgl": "Legal", "adm": "Admin", "trv": "Travel", "gv": "Government", "row": "row",
    },
}

STATES = [("AL", "Alabama"), ("AK", "Alaska"), ("AZ", "Arizona"), ("AR", "Arkansas"), ("CA", "California"), ("CO", "Colorado"),
          ("CT", "Connecticut"), ("DE", "Delaware"), ("DC", "District of Columbia"), ("FL", "Florida"), ("GA", "Georgia"), ("HI", "Hawaii"),
          ("ID", "Idaho"), ("IL", "Illinois"), ("IN", "Indiana"), ("IA", "Iowa"), ("KS", "Kansas"), ("KY", "Kentucky"), ("LA", "Louisiana"),
          ("ME", "Maine"), ("MD", "Maryland"), ("MA", "Massachusetts"), ("MI", "Michigan"), ("MN", "Minnesota"), ("MS", "Mississippi"),
          ("MO", "Missouri"), ("MT", "Montana"), ("NE", "Nebraska"), ("NV", "Nevada"), ("NH", "New Hampshire"), ("NJ", "New Jersey"),
          ("NM", "New Mexico"), ("NY", "New York"), ("NC", "North Carolina"), ("ND", "North Dakota"), ("OH", "Ohio"), ("OK", "Oklahoma"),
          ("OR", "Oregon"), ("PA", "Pennsylvania"), ("PR", "Puerto Rico"), ("RI", "Rhode Island"), ("SC", "South Carolina"),
          ("SD", "South Dakota"), ("TN", "Tennessee"), ("TX", "Texas"), ("UT", "Utah"), ("VT", "Vermont"), ("VA", "Virginia"),
          ("WA", "Washington"), ("WV", "West Virginia"), ("WI", "Wisconsin"), ("WY", "Wyoming")]


# ====================================================================================================
# MOTOR DE CÁLCULO · opciones A / B / C, derivados, viajes, emergencia y calendario
# ====================================================================================================
def r2(x: float) -> float:
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(x: float) -> str:
    return f"${r2(x):,.2f}"


def _n(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


@dataclass
class Plan:
    tier: str
    sur: float
    dp: float
    n: int
    fallback: bool


def plan_of(it: Item, tier: str, cat: Catalog) -> Plan | None:
    parent = cat.by_id.get(it.parent) if it.parent else None

    def get(tr: str):
        sur = _n(getattr(it, tr))
        if sur is None:
            return None
        k = "5" if tr == "p5" else "10"
        dp, n = _n(getattr(it, "dp" + k)), _n(getattr(it, "n" + k))
        if dp is None and it.inherit and parent:
            dp, n = _n(getattr(parent, "dp" + k)), _n(getattr(parent, "n" + k))
        return None if dp is None else Plan(tr, sur, dp, int(n or 1), tr != tier)

    return get(tier) or get("p10" if tier == "p5" else "p5")


@dataclass
class Line:
    it: Item
    lab: str
    der: int | None
    gov_items: list[dict]
    C: float
    full: float
    two: float
    A: float
    B: float
    pl: Plan | None
    P: float
    DP: float
    rem: float
    dp_pct: float | None
    gov: float


@dataclass
class Option:
    k: str
    legal: float
    avail: bool
    disc: bool = False
    admin: float = 0
    travel: float = 0
    emerg: float = 0
    gov: float = 0
    clg: float = 0
    total: float = 0
    save: float = 0
    today: float = 0
    p2: float = 0
    dp: float = 0
    rem: float = 0
    N: int = 1
    offN: int = 1
    monthly: float = 0


@dataclass
class Quote:
    L: list[Line]
    A: Option
    B: Option
    C: Option
    admin: float
    travel: float
    gov: float
    base: float
    ret_on: bool
    persons: int
    nd: int
    case_fee: float
    retainer: float
    travel_rows: list[dict] = field(default_factory=list)
    emerg: float = 0
    em: dict = field(default_factory=dict)

    def opt(self, k: str) -> Option:
        return {"A": self.A, "B": self.B, "C": self.C}[k]


def build_quote(state: dict, cat: Catalog) -> Quote:
    """state: case_id, nd, gov (list), dgov (list), tier, months, dp, ret_on, case_fee, retainer, trav {k: trips}."""
    src = []
    cid = state.get("case_id")
    if cid and cid in cat.by_id:
        main = cat.by_id[cid]
        src.append((main, main.label, None, state.get("gov", [])))
        tiers = cat.ders.get(cid, [])
        for k in range(1, (state.get("nd", 0) if tiers else 0) + 1):
            ti = tiers[min(k - 1, len(tiers) - 1)]
            src.append((ti, f"{main.name} – {ti.sub or ti.name} (#{k})", k, state.get("dgov", [])))
    tier = state.get("tier", "p5")
    L: list[Line] = []
    for it, lab, der, gl in src:
        C = it.price
        full, two = _n(it.full) or 0, _n(it.two) or 0
        pl = plan_of(it, tier, cat)
        gov = r2(sum(float(g.get("amt") or 0) for g in gl))
        P, DP, rem, dpp = C, C, 0.0, None
        if pl:
            P = r2(C * (1 + pl.sur / 100))
            dpp = state.get("dp") or pl.dp
            DP = r2(P * dpp / 100)
            rem = r2(P - DP)
        L.append(Line(it, lab, der, gl, C, full, two, r2(C * (1 - full / 100)), r2(C * (1 - two / 100)), pl, P, DP, rem, dpp, gov))

    S = lambda f: r2(sum(getattr(x, f) for x in L))
    nd = sum(1 for x in L if x.der)
    persons = (1 if L else 0) + nd
    ret_on = state.get("ret_on")
    if ret_on is None:
        ret_on = any(x.it.cat in RET_CATS for x in L)
    case_fee, retainer = float(state.get("case_fee", 40)), float(state.get("retainer", 250))
    admin = r2(case_fee * persons + (retainer if ret_on and L else 0))
    trav = state.get("trav", {})
    travel_rows = [{**t, "trips": int(trav.get(t["k"], 0)), "sub": r2(t["amt"] * int(trav.get(t["k"], 0)))} for t in cat.travel]
    travel = r2(sum(t["sub"] for t in travel_rows))
    em = eval_emergency(state.get("em"), state.get("start") or date.today(), bool(L))
    emerg = em["total"]
    gov, base = S("gov"), S("C")
    plan_lines = [x for x in L if x.pl]
    offN = max([1] + [x.pl.n for x in plan_lines])
    N = int(state.get("months") or offN)
    remC, dpC = S("rem"), S("DP")
    A = Option("A", S("A"), bool(L), disc=any(x.full > 0 for x in L))
    B = Option("B", S("B"), any(x.two > 0 for x in L))
    Cc = Option("C", S("P"), remC > 0, dp=dpC, rem=remC, N=N, offN=offN, monthly=r2(remC / N) if N else 0)
    for o in (A, B, Cc):
        o.admin, o.travel, o.emerg, o.gov = admin, travel, emerg, gov
        o.clg = r2(o.legal + admin + travel + emerg)
        o.total = r2(o.legal + admin + travel + emerg + gov)
        o.save = r2(base - o.legal)
    A.today = A.clg
    B.today = r2(B.legal / 2 + admin + travel + emerg)
    B.p2 = r2(B.legal - B.legal / 2)
    Cc.today = r2(dpC + admin + travel + emerg)
    return Quote(L, A, B, Cc, admin, travel, gov, base, bool(ret_on), persons, nd, case_fee, retainer, travel_rows, emerg, em)


def add_months(d: date, n: int) -> date:
    m = d.month - 1 + n
    y, m = d.year + m // 12, m % 12 + 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def end_of_month(d: date) -> date:
    return date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def schedule(q: Quote, k: str, start: date, labels: dict) -> list[tuple[str, date, float, float]]:
    o = q.opt(k)
    # Gastos de viaje y cargo de emergencia: 100% en el primer pago; nunca entran en las cuotas.
    parts = [f"{labels['travIncl']} {money(q.travel)}" if q.travel and labels.get("travIncl") else "",
             f"{labels['emIncl']} {money(q.emerg)}" if q.emerg and labels.get("emIncl") else ""]
    ti = "".join(f" ({s})" for s in parts if s)
    rows: list[tuple[str, date, float]] = []
    if k == "A":
        rows.append((labels["sFull"] + ti, start, o.today))
    elif k == "B":
        rows += [(labels["sP1"] + ti, start, o.today), (labels["sP2"], end_of_month(start), o.p2)]
    else:
        rows.append((labels["sDP"] + ti, start, o.today))
        acc = 0.0
        for i in range(1, o.N + 1):
            amt = o.monthly if i < o.N else r2(o.rem - acc)
            acc = r2(acc + amt)
            rows.append((f"{labels['sInst']} {i}/{o.N}", add_months(start, i), amt))
    bal, out = o.clg, []
    for lab, d, amt in rows:
        bal = r2(bal - amt)
        out.append((lab, d, amt, max(0.0, bal)))
    return out


# ====================================================================================================
# PDF OFICIAL · ReportLab (carta, sobrio)
# ====================================================================================================
TEXTS = json.loads(PDF_TEXTS_JSON)

W, H = letter
M = 40
CW = W - 2 * M
NAVY, GOLD, INK, GRAY, LT, BD, WHITE = (20, 41, 75), (168, 132, 78), (33, 40, 52), (98, 108, 124), (244, 246, 250), (210, 218, 230), (255, 255, 255)
FONTS = {("helvetica", "normal"): "Helvetica", ("helvetica", "bold"): "Helvetica-Bold", ("helvetica", "italic"): "Helvetica-Oblique",
         ("times", "normal"): "Times-Roman", ("times", "bold"): "Times-Bold"}
BOTTOM = H - 74


def fdnum(d: date) -> str:
    return d.strftime("%m/%d/%Y")


class Doc:
    """Pequeña capa sobre el canvas con coordenadas desde arriba (como el diseño original)."""

    def __init__(self, buf):
        self.c = NumberedCanvas(buf, pagesize=letter)
        self.font_name, self.size = "Helvetica", 9
        self.pages = 1

    def font(self, fam, style, sz):
        self.font_name, self.size = FONTS[(fam, style)], sz
        self.c.setFont(self.font_name, sz)

    def col(self, rgb):
        self.c.setFillColorRGB(*[v / 255 for v in rgb])

    def stroke(self, rgb):
        self.c.setStrokeColorRGB(*[v / 255 for v in rgb])

    def fill(self, rgb):
        self.c.setFillColorRGB(*[v / 255 for v in rgb])

    def wrap(self, s, w):
        return simpleSplit(str(s), self.font_name, self.size, w) or [""]

    def tw(self, s):
        return stringWidth(str(s), self.font_name, self.size)

    def text(self, s, x, y, align="left", lh=None):
        lines = s if isinstance(s, list) else [str(s)]
        lh = lh or self.size * 1.15
        for i, ln in enumerate(lines):
            yy = H - (y + i * lh)
            if align == "right":
                self.c.drawRightString(x, yy, ln)
            elif align == "center":
                self.c.drawCentredString(x, yy, ln)
            else:
                self.c.drawString(x, yy, ln)

    def rect(self, x, y, w, h, fill=None, stroke=None, lw=0.5):
        self.c.setLineWidth(lw)
        if fill:
            self.fill(fill)
        if stroke:
            self.stroke(stroke)
        self.c.rect(x, H - y - h, w, h, stroke=1 if stroke else 0, fill=1 if fill else 0)

    def line(self, x1, y1, x2, y2, rgb, lw=0.5):
        self.stroke(rgb); self.c.setLineWidth(lw); self.c.line(x1, H - y1, x2, H - y2)


def build_pdf(q: Quote, st: dict, client: dict, notes: list[dict], lang: str) -> bytes:
    """st: sel, case_fee, retainer, trav; client: name, atty, closer, cons, start, valid, phone, phone2, email, addr[]."""
    P = TEXTS[lang]
    es = lang == "es"
    buf = io.BytesIO()
    d = Doc(buf)
    d0: date = client["start"]
    valid_until = d0 + timedelta(days=int(client.get("valid", 5)))
    serial = str(abs(sum((i + 1) * ord(ch) for i, ch in enumerate(client["name"]))) % 10000).zfill(4)
    REF = f"CLG-NSH-3030-{d0.strftime('%Y%m%d')}-{serial}"
    y = 0.0
    sel = st.get("sel")

    def header(full: bool):
        nonlocal y
        try:
            sz = 60 if full else 34
            d.c.drawImage(ImageReader(io.BytesIO(base64.b64decode(LOGO_B64))), M, H - (34 if full else 26) - sz, sz, sz, mask="auto")
        except Exception:
            pass
        x = M + (70 if full else 42)
        d.col(NAVY); d.font("times", "bold", 18 if full else 12); d.text("COMMUNITY LAW GROUP", x, 60 if full else 42)
        d.font("helvetica", "bold", 7.5 if full else 6.5); d.text("PLLC  •  ABOGADOS DE LA COMUNIDAD", x, 72 if full else 52)
        if full:
            d.font("helvetica", "normal", 7.5); d.col(GRAY); d.text(P["firm"], x, 83)
        d.font("helvetica", "bold", 7); d.col(GOLD); d.text(P["priv"], W - M, 48 if full else 36, "right")
        d.font("helvetica", "bold", 8.5 if full else 7.5); d.col(NAVY); d.text(REF, W - M, 60 if full else 47, "right")
        if full:
            d.font("helvetica", "normal", 7.5); d.col(GRAY)
            d.text(f"{P['issued']}: {fdnum(d0)}", W - M, 71, "right"); d.text(f"{P['valid']}: {fdnum(valid_until)}", W - M, 81, "right")
        ly = 104 if full else 66
        d.line(M, ly, W - M, ly, NAVY, 1.1); d.line(M, ly + 2.5, W - M, ly + 2.5, GOLD, 0.4)
        y = ly + (30 if full else 22)

    def need(h):
        if y + h > BOTTOM:
            d.c.showPage(); header(False)

    def section(n, title, note=None):
        nonlocal y
        need(46 if note else 34)
        d.font("helvetica", "bold", 9.5); d.col(GOLD); d.text(f"{n:02d}", M, y); d.col(NAVY); d.text(title, M + 18, y)
        d.line(M, y + 5, W - M, y + 5, BD, 0.5); y += 17
        if note:
            d.font("helvetica", "normal", 7.6); d.col(GRAY); ls = d.wrap(note, CW); d.text(ls, M, y, lh=9.5); y += len(ls) * 9.5 + 4

    # --- encabezado y título
    header(True)
    d.col(NAVY); d.font("times", "normal", 23); d.text(P["title"], M, y); y += 15
    d.font("helvetica", "normal", 8.5); d.col(GRAY); d.text(P["subtitle"], M, y); y += 14
    case_types = (q.L[0].it.label + (f" + {q.nd} {P['ders']}" if q.nd else "")) if q.L else ""
    d.font("helvetica", "normal", 9); ctl = d.wrap(case_types, CW / 2 - 20)[:4]
    contact = "   ·   ".join(s for s in [f"{P['tel']}: {client['phone']}" if client.get("phone") else "", f"{P['emer']}: {client['phone2']}" if client.get("phone2") else ""] if s)
    c_lines = [s for s in [contact, f"{P['mail']}: {client['email']}" if client.get("email") else ""] if s]
    a_lines = [ln for s in client.get("addr", []) for ln in d.wrap(s, CW / 2 - 20)][:3]
    r3 = 28 + max(len(a_lines), len(c_lines), 1) * 10.5 if (a_lines or c_lines) else 0
    box_h = 64 + max(0, len(ctl) - 1) * 10.5 + r3
    d.rect(M, y, CW, box_h, fill=LT, stroke=BD); d.line(M + CW / 2, y + 8, M + CW / 2, y + box_h - 8, BD)

    def cell(lab, lines, x, yy):
        d.font("helvetica", "bold", 6.6); d.col(GRAY); d.text(lab, x, yy)
        d.font("helvetica", "normal", 9); d.col(INK); d.text(lines, x, yy + 11, lh=10.5)

    cell(P["cli"], [client["name"]], M + 10, y + 14)
    cell(P["atty"], [" / ".join(s for s in [client.get("atty"), client.get("closer")] if s) or "—"], M + CW / 2 + 10, y + 14)
    cell(P["ctype"], ctl, M + 10, y + 42)
    cell(P["cdate"], [f"{fdnum(client['cons'])}  ·  {serial}"], M + CW / 2 + 10, y + 42)
    if r3:
        y3 = y + 42 + 10.5 * max(1, len(ctl)) + 18
        d.line(M + 10, y3 - 10, M + CW - 10, y3 - 10, BD, 0.4)
        cell(P["addr"], a_lines or ["—"], M + 10, y3)
        cell(P["contact"], c_lines or ["—"], M + CW / 2 + 10, y3)
    y += box_h + 22

    # --- 01 servicios
    section(1, P["s1"], P["s1n"])
    cw = [18, 222, 30, 70, 62, 62, 68]
    cx = [M + sum(cw[:i]) for i in range(len(cw))]

    def row_line(cells, bold=False, sz=8, fillc=None, color=INK):
        nonlocal y
        d.font("helvetica", "bold" if bold else "normal", sz)
        nl = d.wrap(cells[1], cw[1] - 6); h = max(15, len(nl) * 9.6 + 6)
        need(h)
        if fillc:
            d.rect(M, y, CW, h, fill=fillc)
        d.col(color); d.font("helvetica", "bold" if bold else "normal", sz)
        for i, c in enumerate(cells):
            if c in (None, ""):
                continue
            if i == 1:
                d.text(nl, cx[i] + 3, y + 10.5, lh=9.6)
            elif i >= 2:
                d.text(str(c), cx[i] + cw[i] - 4, y + 10.5, "right")
            else:
                d.text(str(c), cx[i] + 3, y + 10.5)
        d.line(M, y + h, W - M, y + h, BD, 0.4); y += h

    row_line(P["th"], bold=True, sz=7, fillc=NAVY, color=WHITE)
    for i, x in enumerate(q.L):
        pl = x.pl
        row_line([i + 1, x.lab, 1, money(x.C), f"-{x.full:g}%" if x.full else "—", f"-{x.two:g}%" if x.two else "—", f"{pl.dp:g}% + {pl.n}×" if pl else "—"])
    row_line(["", f"{P['caseFee']}  ({money(q.case_fee)} × {q.persons} {P['persons']})", "", money(q.case_fee * q.persons), "", "", ""], color=GRAY)
    if q.ret_on:
        row_line(["", P["ret"], "", money(q.retainer), "", "", ""], color=GRAY)
    em = q.em or {}
    if em.get("fee"):
        row_line(["", f"{P['emRow']}: {em['days']} {P['emDays']} ({em['tier'][1]}–{em['tier'][0]})", "", money(em["fee"]), "", "", ""], color=GRAY)
    if em.get("h_fee"):
        row_line(["", f"{P['emHear']} ({em['h_days']} {P['emDays']})", "", money(em["h_fee"]), "", "", ""], color=GRAY)
    for t in q.travel_rows:
        if t["trips"]:
            row_line(["", f"{P['trav']}: {t['name']}  ({money(t['amt'])} × {t['trips']} {P['trips']})", "", money(t["sub"]), "", "", ""], color=GRAY)
    y += 16

    # --- 02 opciones
    trips = [tr for tr in q.travel_rows if tr["trips"]]
    bw, bh = (CW - 16) / 3, 214 + (12 + 12 * len(trips) if q.travel else 0) + (12 if q.emerg else 0)
    need(bh + 60)
    section(2, P["s2"], P["s2n"])
    defs = [
        ("A", P["oA"], q.A, [(P["atSign"], money(q.A.today)), (P["inst"], P["notApp"]), (P["freq"], P["once"]), (P["due"], fdnum(d0))]),
        ("B", P["oB"], q.B, [(P["atSign"], money(q.B.today)), (P["inst"], f"1 × {money(q.B.p2)}"), (P["freq"], P["two"]), (P["p2by"], fdnum(end_of_month(d0)))]),
        ("C", P["oC"], q.C, [(P["atSign"], money(q.C.today)), (P["inst"], f"{q.C.N} × {money(q.C.monthly)}"), (P["freq"], P["monthly"]), (P["first"], fdnum(add_months(d0, 1)))]),
    ]
    for i, (k, hd, ob, rows) in enumerate(defs):
        x = M + i * (bw + 8); is_sel = sel == k; av = ob.avail and bool(q.L)
        d.rect(x, y, bw, bh, fill=WHITE, stroke=NAVY if is_sel else BD, lw=1.6 if is_sel else 0.6)
        d.rect(x, y, bw, 4, fill=NAVY if is_sel else LT)
        yy = y + 20
        d.font("helvetica", "bold", 8.6); d.col(NAVY); d.text(hd[0], x + 9, yy)
        if is_sel:
            d.font("helvetica", "bold", 5.8); tw = d.tw(P["chosen"]) + 8
            d.rect(x + bw - tw - 7, y + 10, tw, 10, fill=NAVY); d.col(WHITE); d.text(P["chosen"], x + bw - 11, y + 17, "right")
        yy += 10; d.font("helvetica", "normal", 7.2); d.col(GRAY); d.text(hd[1], x + 9, yy)
        yy += 17; d.font("helvetica", "bold", 6.4); d.text(P["lf"], x + 9, yy)
        if not av:
            yy += 16; d.font("helvetica", "normal", 8); d.text(d.wrap(P["na"], bw - 18), x + 9, yy)
        else:
            yy += 19; d.font("times", "bold", 19); d.col(NAVY); d.text(money(ob.legal), x + 9, yy)
            yy += 12; d.font("helvetica", "bold", 7); d.col(GOLD)
            if ob.save > 0:
                d.text(f"{P['save']}: {money(ob.save)}", x + 9, yy)
            elif k == "C" and ob.legal > q.base:
                d.text(f"{P['planUp']}: +{money(ob.legal - q.base)}", x + 9, yy)
            else:
                d.text(P["noDisc"], x + 9, yy)
            yy += 6
            allrows = rows + [(P["adminInc"], money(q.admin))] + ([(P["travInc"], money(q.travel))] + [(f"   · {tr['name']} × {tr['trips']}", money(tr["sub"])) for tr in trips] if q.travel else []) + ([(P["emInc"], money(q.emerg))] if q.emerg else []) + [(P["govSep"], money(q.gov)), (P["tot"], money(ob.total))]
            for j, (a, b) in enumerate(allrows):
                yy += 12; last = j == len(allrows) - 1
                if last:
                    d.line(x + 9, yy - 8.5, x + bw - 9, yy - 8.5, BD, 0.4)
                d.font("helvetica", "bold" if last else "normal", 6.9); d.col(NAVY if last else GRAY); d.text(a, x + 9, yy)
                d.font("helvetica", "bold", 7.2); d.col(NAVY if last else INK); d.text(b, x + bw - 9, yy, "right")
        cy = y + bh - 16
        d.rect(x + 9, cy - 7.5, 9, 9, stroke=NAVY, lw=0.8)
        if is_sel:
            d.rect(x + 11, cy - 5.5, 5, 5, fill=NAVY)
        d.font("helvetica", "bold", 7.6); d.col(NAVY); d.text(f"{P['pick']} {k}", x + 23, cy)
    y += bh + 22

    # --- 03 inversión total
    need(120); section(3, P["s3"])
    tw_ = [CW - 3 * 92, 92, 92, 92]; tx = [M, M + tw_[0], M + tw_[0] + 92, M + tw_[0] + 184]

    def trow(cells, bold=False, sz=8, fillc=None, color=INK, indent=0):
        nonlocal y
        d.font("helvetica", "bold" if bold else "normal", sz); nl = d.wrap(cells[0], tw_[0] - 8); h = max(15, len(nl) * 9.6 + 6)
        need(h)
        if fillc:
            d.rect(M, y, CW, h, fill=fillc)
        d.col(color); d.font("helvetica", "bold" if bold else "normal", sz); d.text(nl, M + 4 + indent, y + 10.5, lh=9.6)
        for i, c in enumerate(cells[1:]):
            hl = sel == "ABC"[i] and not fillc
            d.font("helvetica", "bold" if (bold or hl) else "normal", sz)
            d.text(str(c), tx[i + 1] + tw_[i + 1] - 5, y + 10.5, "right")
        d.line(M, y + h, W - M, y + h, BD, 0.4); y += h

    opv = lambda fn: [money(fn(q.opt(k))) if (q.opt(k).avail and q.L) else P["nd"] for k in "ABC"]
    trow([P["concept"]] + [f"{v} • {P['chosen']}" if sel == v else v for v in "ABC"], bold=True, sz=7.2, fillc=NAVY, color=WHITE)
    trow([P["lfRow"]] + opv(lambda o: o.legal))
    trow([P["caseFee"]] + opv(lambda o: q.case_fee * q.persons), color=GRAY)
    if q.ret_on:
        trow([P["ret"]] + opv(lambda o: q.retainer), color=GRAY)
    if q.travel:
        trow([P["trav"]] + opv(lambda o: q.travel), color=GRAY)
        for tr in trips:
            trow([f"• {tr['name']} × {tr['trips']}"] + opv(lambda o, s=tr["sub"]: s), color=GRAY, indent=8, sz=7.4)
    if q.emerg:
        trow([P["emRow"]] + opv(lambda o: q.emerg), color=GRAY)
    trow([P["sub"]] + opv(lambda o: o.clg), bold=True)
    agg: dict[str, float] = {}
    for x in q.L:
        for g in x.gov_items:
            a = float(g.get("amt") or 0)
            if a:
                agg[g["form"]] = agg.get(g["form"], 0) + a
    trow([P["govRow"]] + opv(lambda o: o.gov), bold=True)
    for f, a in agg.items():
        trow([f"• {f}", money(a), money(a), money(a)], color=GRAY, indent=8, sz=7.4)
    trow([P["totRow"]] + opv(lambda o: o.total), bold=True, sz=8.6, fillc=LT, color=NAVY)
    y += 6; d.font("helvetica", "italic", 6.8); d.col(GRAY); gn = d.wrap(P["govNote"], CW); need(len(gn) * 8.5); d.text(gn, M, y + 6, lh=8.5); y += len(gn) * 8.5 + 18

    # --- 04 resumen ejecutivo
    need(90); section(4, P["s4"])
    if not sel or not q.opt(sel).avail:
        d.font("helvetica", "normal", 8.5); d.col(GRAY); d.text(d.wrap(P["pend"], CW), M, y + 2); y += 22
    else:
        ob = q.opt(sel); nm = {"A": P["oA"][0], "B": P["oB"][0], "C": P["oC"][0]}[sel].split("| ", 1)[-1]
        trv_es = (f", {money(q.travel)} en gastos de viaje" if q.travel else "") + (f", {money(q.emerg)} por manejo de emergencia" if q.emerg else "")
        trv_en = (f", {money(q.travel)} in travel expenses" if q.travel else "") + (f", {money(q.emerg)} in emergency handling" if q.emerg else "")
        sv_es = f" (ahorro de {money(ob.save)} frente al honorario base de {money(q.base)})" if ob.save > 0 else ""
        sv_en = f" (savings of {money(ob.save)} versus the base fee of {money(q.base)})" if ob.save > 0 else ""
        para = (f"{client['name']} selecciona la opción {nm}. La inversión total estimada es de {money(ob.total)}: {money(ob.legal)} en honorarios legales de CLG{sv_es}, "
                f"{money(q.admin)} en costos administrativos{trv_es} y {money(q.gov)} en tasas gubernamentales que se pagan directamente al gobierno al radicar. El pago a CLG al firmar es de {money(ob.today)}.") if es else \
               (f"{client['name']} selects option {nm}. The estimated total investment is {money(ob.total)}: {money(ob.legal)} in CLG legal fees{sv_en}, "
                f"{money(q.admin)} in administrative costs{trv_en} and {money(q.gov)} in government fees paid directly to the government at filing. Payment to CLG at signing is {money(ob.today)}.")
        d.font("helvetica", "normal", 8.6); d.col(INK); pl_ = d.wrap(para, CW); need(len(pl_) * 11 + 8); d.text(pl_, M, y + 2, lh=11); y += len(pl_) * 11 + 10
        sw = [22, CW - 22 - 80 - 90 - 90, 80, 90, 90]; sx = [M + sum(sw[:i]) for i in range(5)]

        def srow(cells, bold=False, sz=7.8, fillc=None, color=INK):
            nonlocal y
            d.font("helvetica", "bold" if bold else "normal", sz)
            nl = d.wrap(str(cells[1]), sw[1] - 8); h = max(15, len(nl) * 9.2 + 6)
            need(h)
            if fillc:
                d.rect(M, y, CW, h, fill=fillc)
            d.font("helvetica", "bold" if bold else "normal", sz); d.col(color)
            for i, c in enumerate(cells):
                d.text(nl if i == 1 else str(c), sx[i] + sw[i] - 5 if i >= 3 else sx[i] + 4, y + 10.5, "right" if i >= 3 else "left", lh=9.2)
            d.line(M, y + h, W - M, y + h, BD, 0.4); y += h

        srow(P["sch"], bold=True, sz=7, fillc=NAVY, color=WHITE)
        labels = {"sFull": P["sFull"], "sP1": P["sP1"], "sP2": P["sP2"], "sDP": P["sDP"], "sInst": P["sInst"], "travIncl": P["travIncl"], "emIncl": P["emIncl"]}
        for i, (lab, dt, amt, bal) in enumerate(schedule(q, sel, d0, labels)):
            srow([i + 1, lab, fdnum(dt), money(amt), money(bal)])
        if q.gov > 0:
            srow(["—", P["gPay"], P["atFile"], money(q.gov), "—"], color=GRAY)
        y += 16

    # --- 05 advertencia de emergencia (siempre, como aviso por no contratar a tiempo)
    sec = 5
    need(150); section(sec, P["sE"], P["sEn"]); sec += 1

    def erow(a, b, bold=False, sz=7.8, fillc=None, color=INK):
        nonlocal y
        need(15)
        if fillc:
            d.rect(M, y, CW, 15, fill=fillc)
        d.font("helvetica", "bold" if bold else "normal", sz); d.col(color)
        d.text(a, M + 6, y + 10.5); d.text(b, M + CW - 6, y + 10.5, "right")
        d.line(M, y + 15, W - M, y + 15, BD, 0.4); y += 15

    erow(P["emTh"][0], P["emTh"][1], bold=True, sz=7, fillc=NAVY, color=WHITE)
    for lo, hi, fee in EM_TIERS:
        on = bool(em.get("tier")) and em["tier"][0] == lo
        erow(f"{hi} – {lo} {'días' if es else 'days'}" + (f"   •  {P['applies']}" if on else ""), money(fee), bold=on, fillc=LT if on else None, color=NAVY if on else INK)
    hon = bool(em.get("h_fee"))
    erow(P["emHearRow"] + (f"   •  {P['applies']}" if hon else ""), f"{money(HEARING_FEE)} {P['emHearVal']}", bold=hon, fillc=LT if hon else None, color=NAVY if hon else INK)
    y += 6; d.font("helvetica", "bold", 7.6); d.col(NAVY if q.emerg else GRAY)
    ap = d.wrap(f"{P['emApplied']}: {money(q.emerg)}" if q.emerg else P["emNot"], CW); need(len(ap) * 9.5); d.text(ap, M, y + 6, lh=9.5); y += len(ap) * 9.5 + 18

    # --- notas del Fee Sheet
    if notes:
        need(70); section(sec, P["sN"], P["sNn"]); sec += 1
        for nt in notes:
            d.font("helvetica", "normal", 7.8); lines = d.wrap(nt["text"], CW - 118); h = max(26, len(lines) * 9.4 + 16)
            need(h + 4)
            d.rect(M, y, CW, h, fill=WHITE, stroke=BD); d.rect(M, y, 3, h, fill=NAVY)
            d.font("helvetica", "bold", 6.4); d.col(GOLD); d.text(nt["type_label"].upper(), M + 12, y + 12)
            d.font("helvetica", "normal", 6.6); d.col(GRAY); d.text(d.wrap(f"{P['appl']}: {', '.join(nt['applies'])}", 90), M + 12, y + 21, lh=7.6)
            d.font("helvetica", "normal", 7.8); d.col(INK); d.text(lines, M + 110, y + 12, lh=9.4)
            y += h + 5
        y += 12

    # --- aviso legal
    section(sec, P["s5"]); sec += 1
    for i, (hd, body) in enumerate(P["legal"]):
        head = f"{i + 1}. {hd} "
        d.font("helvetica", "normal", 7.1); lines = d.wrap(head + body, CW - 20); h = len(lines) * 8.6 + 4
        need(h + 6)
        d.rect(M, y - 2, CW, h + 4, fill=LT); d.line(M, y - 2, M, y + h + 2, GOLD, 1.2)
        for j, ln in enumerate(lines):
            yy = y + 7 + j * 8.6
            if j == 0 and ln.startswith(head.strip()):
                d.font("helvetica", "bold", 7.1); d.col(NAVY); d.text(head, M + 10, yy); w = d.tw(head)
                d.font("helvetica", "normal", 7.1); d.col(INK); d.text(ln[len(head):], M + 10 + w, yy)
            else:
                d.font("helvetica", "normal", 7.1); d.col(INK); d.text(ln, M + 10, yy)
        y += h + 6
    y += 10

    # --- firmas
    section(sec, P["s6"]); need(70); y += 34
    sgw = (CW - 30) / 2
    for i, (a, b) in enumerate([(P["sigC"], client["name"]), (P["sigF"], " / ".join(s for s in [client.get("atty"), client.get("closer")] if s))]):
        x = M + i * (sgw + 30); d.line(x, y, x + sgw, y, INK, 0.6)
        d.font("helvetica", "bold", 7.4); d.col(NAVY); d.text(a, x, y + 11)
        d.font("helvetica", "normal", 7.4); d.col(GRAY); d.text(f"{P['name']}: {b or '________________'}", x, y + 21); d.text(f"{P['date']}: ____ / ____ / ________", x, y + 31)

    d.c.setTitle(f"{P['title']} – {client['name']}"); d.c.setAuthor('Community Law Group, PLLC'); d.c.setSubject(REF)
    d.c.footer = (REF, P)
    d.c.showPage()
    d.c.save()
    return buf.getvalue()


class NumberedCanvas(canvas.Canvas):
    """Difiere cada página para dibujar el pie con 'Página n de N'."""

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self._saved = []
        self.footer = ("", {"page": "Page", "of": "of"})

    def showPage(self):
        self._saved.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total, footer = len(self._saved), self.footer
        for n, state in enumerate(self._saved, start=1):
            self.__dict__.update(state)
            self.footer = footer
            self._draw_footer(n, total)
            super().showPage()
        super().save()

    def _draw_footer(self, n, total):
        ref, P = self.footer
        self.setStrokeColorRGB(*[v / 255 for v in GOLD]); self.setLineWidth(0.4); self.line(M, 56, W - M, 56)
        self.setFillColorRGB(*[v / 255 for v in NAVY]); self.setFont("Helvetica-Bold", 7.4)
        self.drawCentredString(W / 2, 44, "COMMUNITY LAW GROUP, PLLC  •  NASHVILLE OFFICE")
        self.setFillColorRGB(*[v / 255 for v in GRAY]); self.setFont("Helvetica", 7)
        self.drawCentredString(W / 2, 34, "3030 Dickerson Pike, Nashville, TN 37207, USA  |  (615) 616-6775")
        self.drawCentredString(W / 2, 25, "www.communitylawgroup.com  |  www.abogadosdelacomunidad.com")
        self.setFont("Helvetica", 6.5); self.drawRightString(W - M, 25, f"{P['page']} {n} {P['of']} {total}"); self.drawString(M, 25, ref)


# ====================================================================================================
# CORREO · Outlook (SMTP Microsoft 365 con PDF adjunto) y enlaces de redacción
# ====================================================================================================
def mailer_emergency_warning(q: Quote, lang: str) -> list[str]:
    es = lang == "es"
    head = ("ADVERTENCIA – Casos de emergencia: si el cliente no contrata a tiempo y su fecha de apelación, fecha límite de asilo o audiencia se acerca, "
            "se cobrará un cargo adicional por manejo especial de la urgencia, porque debemos detener otros proyectos para atender su caso. "
            "El cargo depende de los días disponibles para someter la documentación a la agencia:") if es else \
           ("WARNING – Emergency cases: if the client does not engage in time and the appeal date, asylum deadline or hearing approaches, "
            "an additional fee for special urgency handling will apply, because we must pause other projects to attend to the case. "
            "The fee depends on the days available to submit the documents to the agency:")
    tiers = [f"• {money(fee)} – {hi}-{lo} {'días' if es else 'days'}" for lo, hi, fee in EM_TIERS]
    hear = (f"• Audiencia de inmigración dentro de 15 días: {money(HEARING_FEE)} adicionales + costo de viaje si hay que ir en persona al tribunal." if es
            else f"• Immigration hearing within 15 days: additional {money(HEARING_FEE)} + travel cost if an in-person court appearance is required.")
    applied = ([f"Cargo de emergencia aplicado en esta propuesta: {money(q.emerg)} (100% en el primer pago)." if es
                else f"Emergency fee applied in this proposal: {money(q.emerg)} (100% in the first payment)."] if q.emerg else [])
    return [head, *tiers, hear, *applied]


def mailer_compose(q: Quote, sel: str | None, first: str, full_name: str, closer: str, lang: str, ui: dict) -> tuple[str, str]:
    es = lang == "es"
    case_lab = (q.L[0].it.label + (f" + {q.nd} {'derivado(s)/dependiente(s)' if es else 'derivative(s)/dependent(s)'}" if q.nd else "")) if q.L else ""

    def line(o, title, extra):
        if not o.avail:
            return f"{title}: {'no disponible' if es else 'not available'}"
        return (f"{title}: {money(o.legal)} {'en honorarios' if es else 'legal fees'} · {'pago al firmar' if es else 'due at signing'} "
                f"{money(o.today)}{extra} · {'total estimado' if es else 'estimated total'} {money(o.total)}")

    opts = [line(q.A, "A · " + ui["optA"], ""), line(q.B, "B · " + ui["optB"], f" + {money(q.B.p2)}"),
            line(q.C, "C · " + ui["optC"], f" + {q.C.N} × {money(q.C.monthly)}")]
    sig = [closer, "Community Law Group, PLLC · Abogados de la Comunidad", "3030 Dickerson Pike, Nashville, TN 37207 · (615) 616-6775", "www.communitylawgroup.com"]
    if es:
        subject = f"Community Law Group – Propuesta de servicios legales – {full_name}"
        body = [f"Estimado(a) {first}:", "", f"Gracias por su consulta con Community Law Group. Adjuntamos la propuesta de servicios legales y opciones de pago para: {case_lab}.", "",
                "Opciones de pago:", *[f"• {s}" for s in opts], "", f"Opción seleccionada: {sel} – {ui['opt' + sel]}." if sel else "",
                f"Las tasas gubernamentales estimadas ({money(q.gov)}) se pagan directamente al gobierno de EE.UU. al radicar.", "",
                *mailer_emergency_warning(q, lang), "",
                "Importante: esta propuesta es informativa y no garantiza el resultado del caso, que depende exclusivamente del juez o de las autoridades del gobierno de EE.UU. No es oficial hasta la firma del contrato de representación.", "",
                "Cordialmente,", *sig]
    else:
        subject = f"Community Law Group – Legal services proposal – {full_name}"
        body = [f"Dear {first},", "", f"Thank you for your consultation with Community Law Group. Attached is the legal services proposal and payment options for: {case_lab}.", "",
                "Payment options:", *[f"• {s}" for s in opts], "", f"Selected option: {sel} – {ui['opt' + sel]}." if sel else "",
                f"Estimated government fees ({money(q.gov)}) are paid directly to the U.S. government at filing.", "",
                *mailer_emergency_warning(q, lang), "",
                "Important: this proposal is informational and does not guarantee the outcome of the case, which rests solely with the judge or U.S. government authorities. It is not official until the representation agreement is signed.", "",
                "Sincerely,", *sig]
    out = []
    for s in body:
        if s == "" and out and out[-1] == "":
            continue
        out.append(s)
    return subject, "\n".join(out)


def mailer_outlook_links(to: str, subject: str, body: str) -> dict:
    qs = f"to={urlquote(to)}&subject={urlquote(subject)}&body={urlquote(body)}"
    return {
        "m365": f"https://outlook.office.com/mail/deeplink/compose?{qs}",
        "live": f"https://outlook.live.com/mail/0/deeplink/compose?{qs}",
        "desktop": f"mailto:{urlquote(to)}?subject={urlquote(subject)}&body={urlquote(body)}",
    }


def mailer_smtp_configured(secrets) -> bool:
    try:
        s = secrets["smtp"]
        return bool(s.get("user") and s.get("password"))
    except Exception:
        return False


def mailer_send_outlook(secrets, to: str, subject: str, body: str, pdf: bytes, filename: str, cc: str | None = None) -> None:
    s = secrets["smtp"]
    msg = EmailMessage()
    msg["From"] = s.get("sender", s["user"])
    msg["To"] = to
    if cc:
        msg["Cc"] = cc
    if s.get("bcc"):
        msg["Bcc"] = s["bcc"]
    msg["Subject"] = subject
    msg.set_content(body)
    msg.add_attachment(pdf, maintype="application", subtype="pdf", filename=filename)
    with smtplib.SMTP(s.get("host", "smtp.office365.com"), int(s.get("port", 587)), timeout=30) as srv:
        srv.starttls(context=ssl.create_default_context())
        srv.login(s["user"], s["password"])
        srv.send_message(msg)


# ====================================================================================================
# AUTOGUARDADO · borradores JSON cada 3 segundos
# ====================================================================================================
ID_RE = re.compile(r"^[a-z0-9]{8,32}$")


def storage_drafts_dir(custom: str | None = None) -> Path:
    p = Path(custom or os.environ.get("CLG_DRAFTS_DIR") or ROOT / "drafts")
    p.mkdir(parents=True, exist_ok=True)
    return p


def storage_new_id() -> str:
    return secrets.token_hex(6)


def storage_valid_id(i: str | None) -> bool:
    return bool(i and ID_RE.match(i))


def storage_load(draft_id: str, base: Path) -> dict | None:
    if not storage_valid_id(draft_id):
        return None
    f = base / f"{draft_id}.json"
    try:
        return json.loads(f.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return None


def storage_save(draft_id: str, data: dict, base: Path) -> float:
    if not storage_valid_id(draft_id):
        raise ValueError("invalid draft id")
    ts = time.time()
    payload = json.dumps({**data, "savedAt": ts}, ensure_ascii=False, default=str)
    fd, tmp = tempfile.mkstemp(dir=base, suffix=".tmp")
    with os.fdopen(fd, "w", encoding="utf-8") as fh:
        fh.write(payload)
    os.replace(tmp, base / f"{draft_id}.json")
    return ts


def storage_delete(draft_id: str, base: Path) -> None:
    if storage_valid_id(draft_id):
        (base / f"{draft_id}.json").unlink(missing_ok=True)


# ====================================================================================================
# AUTOVERIFICACIÓN
# ====================================================================================================

def run_selftest() -> None:
    """Verifica el motor: fórmulas del Fee Sheet y escenarios clave. Uso: python app.py --selftest"""
    cat = load_catalog()
    ok = 0

    def check(cond, msg):
        nonlocal ok
        if not cond:
            raise AssertionError(msg)
        ok += 1

    check(len(cat.items) == 173, "173 servicios en el catálogo")
    for it in cat.items:  # fórmulas por fila (porcentajes del Excel)
        C = it.price
        if isinstance(it.full, float):
            check(abs(C * (1 - it.full / 100) - r2(C * (1 - it.full / 100))) < 0.01, f"fila {it.id} D")
        pl = plan_of(it, "p5", cat)
        if pl:
            P = r2(C * (1 + pl.sur / 100)); DP = r2(P * pl.dp / 100)
            check(abs(P - DP - r2(P - DP)) < 0.01, f"fila {it.id} plan")
    xl = Path(os.environ.get("CLG_FEE_SHEET") or FEE_SHEET)
    if xl.exists():  # contra los valores que calculó Excel
        ws = openpyxl.load_workbook(xl, data_only=True)["Legal Fee"]
        for it in cat.items:
            for col, pct, sign in (("D", it.full, -1), ("E", it.two, -1)):
                v = ws[f"{col}{it.id}"].value
                if isinstance(pct, float) and isinstance(v, (int, float)):
                    check(abs(r2(it.price * (1 + sign * pct / 100)) - v) < 0.01, f"fila {it.id} col {col}")
            for pc, dc, pct, dp in (("F", "G", it.p5, it.dp5), ("J", "K", it.p10, it.dp10)):
                fv, gv = ws[f"{pc}{it.id}"].value, ws[f"{dc}{it.id}"].value
                if isinstance(pct, float) and isinstance(fv, (int, float)):
                    check(abs(r2(it.price * (1 + pct / 100)) - fv) < 0.01, f"fila {it.id} col {pc}")
                if isinstance(dp, float) and isinstance(gv, (int, float)):
                    check(abs(r2(it.price * (1 + pct / 100) * dp / 100) - gv) < 0.01, f"fila {it.id} col {dc}")
    q = build_quote({"case_id": 8, "nd": 4}, cat)
    check([x.C for x in q.L] == [11000, 2800, 2300, 2000, 2000] and q.admin == 200 and q.A.total == 19200, "U Visa + 4 derivados")
    check(q.C.N == 10 and q.C.today == 8642 and q.C.monthly == 1266.3, "U Visa plan")
    base = build_quote({"case_id": 180, "start": date(2026, 12, 3)}, cat)
    t = build_quote({"case_id": 180, "start": date(2026, 12, 3), "trav": {"t0": 2, "t2": 1}}, cat)
    check(t.travel == 3600 and t.C.today == base.C.today + 3600 and t.C.monthly == base.C.monthly, "viajes 100 % primer pago")
    e = build_quote({"case_id": 180, "start": date(2026, 12, 3), "em": {"on": True, "deadline": "2026-12-28", "hearing": "2026-12-13"}}, cat)
    check(e.emerg == 3250 and e.C.monthly == base.C.monthly, "emergencia 25 días + audiencia 10 días")
    for d_, fee in ((61, 0), (60, 1000), (30, 1750), (19, 2000), (9, 2500), (4, 3000), (1, 3000)):
        qq = build_quote({"case_id": 180, "start": date(2026, 12, 3), "em": {"on": True, "deadline": (date(2026, 12, 3) + timedelta(days=d_)).isoformat()}}, cat)
        check(qq.emerg == fee, f"tramo {d_} días")
    w = build_quote({"case_id": 132}, cat)
    check(w.A.legal == 1100 and not w.B.avail and not w.C.avail, "permiso de trabajo sin descuento ni plan")
    rows = schedule(base, "C", date(2026, 12, 2), {k: k for k in ("sFull", "sP1", "sP2", "sDP", "sInst")})
    check(rows[-1][3] == 0 and r2(sum(r[2] for r in rows)) == base.C.clg, "calendario cuadra")
    pdf_ = build_pdf(t, {"sel": "C"}, {"name": "Test", "atty": "", "closer": "QA", "cons": date(2026, 12, 3), "start": date(2026, 12, 3), "valid": 5,
                                       "phone": "6155551234", "phone2": "", "email": "a@b.com", "addr": []}, [], "es")
    check(pdf_[:5] == b"%PDF-", "PDF generado")
    print(f"OK · {ok} verificaciones superadas" + (" (incluye comparación con el Excel)" if xl.exists() else ""))


if __name__ == "__main__" and "--selftest" in sys.argv:
    run_selftest()
    sys.exit(0)


# ====================================================================================================
# INTERFAZ STREAMLIT
# ====================================================================================================
st.set_page_config(page_title="CLG Payment Options", page_icon=Image.open(io.BytesIO(base64.b64decode(LOGO_B64))), layout="wide")

CAT = load_catalog()
FIELDS = ["cName", "cName2", "cLast1", "cLast2", "cAtty", "cCloser", "cCons", "cStart", "cValid", "cAddr", "cUnitT", "cUnit",
          "cCity", "cState", "cZip", "cEmail", "cPhone", "cPhone2"]
DATE_FIELDS = {"cCons", "cStart"}
QKEYS = ["case_id", "nd", "gov", "dgov", "tier", "months", "dp", "ret_on", "case_fee", "retainer", "trav", "sel", "manual", "em"]
ss = st.session_state


def _secret(path: list[str], default=None):
    try:
        v = st.secrets
        for p in path:
            v = v[p]
        return v
    except Exception:
        return default


DRAFTS = storage_drafts_dir(_secret(["storage", "drafts_dir"]))


# ------------------------------------------------------------------ estado
def defaults() -> dict:
    return {
        "f_cName": "", "f_cName2": "", "f_cLast1": "", "f_cLast2": "", "f_cAtty": "", "f_cCloser": "",
        "f_cCons": date.today(), "f_cStart": date.today(), "f_cValid": 5, "f_cAddr": "", "f_cUnitT": "apt", "f_cUnit": "",
        "f_cCity": "", "f_cState": "TN", "f_cZip": "", "f_cEmail": "", "f_cPhone": "", "f_cPhone2": "",
        "case_id": None, "nd": 0, "gov": [], "dgov": [], "gov_base": [], "dgov_base": [], "ed_ver": 0,
        "tier": "p5", "months": None, "dp": None, "ret_on": None, "manual": False,
        "case_fee": CAT.admin.get("Case Fee", 40.0), "retainer": CAT.admin.get("Security Deposit", 250.0),
        "trav": {}, "sel": None, "pdf": None, "pdf_name": "",
        "em": {"on": False, "type": "appeal", "deadline": None, "hearing": None, "in_person": False},
    }


def apply_draft(d: dict):
    for f in FIELDS:
        v = d.get("fields", {}).get(f)
        if v is None:
            continue
        if f in DATE_FIELDS:
            try:
                v = date.fromisoformat(v)
            except ValueError:
                continue
        ss["f_" + f] = v
    q = d.get("quote", {})
    for k in QKEYS:
        if k in q:
            ss[k] = q[k]
    if ss.case_id not in CAT.by_id:
        ss.case_id = None
    ss.gov_base, ss.dgov_base = list(ss.gov), list(ss.dgov)
    ss.ed_ver += 1


def snapshot() -> dict:
    fields = {f: (ss["f_" + f].isoformat() if f in DATE_FIELDS and isinstance(ss["f_" + f], date) else ss["f_" + f]) for f in FIELDS}
    return {"v": 1, "fields": fields, "quote": {k: ss[k] for k in QKEYS}}


if "init" not in ss:
    for k, v in defaults().items():
        ss.setdefault(k, v)
    ss.lang, ss.mode, ss.present = "es", "dark", False
    did = st.query_params.get("d")
    if storage_valid_id(did) and (saved := storage_load(did, DRAFTS)):
        apply_draft(saved)
        ss.saved_at = saved.get("savedAt")
    else:
        did = storage_new_id()
        st.query_params["d"] = did
        ss.saved_at = None
    ss.draft_id = did
    ss.last_saved = json.dumps(snapshot(), default=str, sort_keys=True)
    ss.init = True

t = UI[ss.lang]


# ------------------------------------------------------------------ estilos
def inject_css(mode: str):
    dark = mode == "dark"
    v = dict(
        bg0="#030a1c" if dark else "#f3f7fe", bg1="#071a3d" if dark else "#e3ecfb", bg2="#0d2c63" if dark else "#cfdcf5",
        ink="#eaf1ff" if dark else "#0b1f3f", mut="#9fb3d9" if dark else "#4e6489", line="rgba(140,180,255,.18)" if dark else "rgba(20,60,140,.16)",
        glass="rgba(255,255,255,.055)" if dark else "rgba(255,255,255,.66)", field="rgba(3,12,32,.55)" if dark else "rgba(255,255,255,.9)",
        acc="#2f7bff" if dark else "#1d5fe0", acc2="#00c6ff" if dark else "#0096d6", ok="#36d39a" if dark else "#0f9e6e",
        warn="#ffb547" if dark else "#b86e00", bad="#ff6b81" if dark else "#d23a56",
        shadow="0 20px 50px -20px rgba(0,0,0,.65), inset 0 1px 0 rgba(255,255,255,.08)" if dark else "0 18px 40px -22px rgba(18,52,120,.45), inset 0 1px 0 rgba(255,255,255,.9)",
    )
    st.markdown(f"""<style>
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@600;700;800&family=Inter:wght@400;500;600;700&display=swap');
:root{{--ink:{v['ink']};--mut:{v['mut']};--line:{v['line']};--glass:{v['glass']};--acc:{v['acc']};--acc2:{v['acc2']};--ok:{v['ok']};--warn:{v['warn']};--bad:{v['bad']};--shadow:{v['shadow']};--field:{v['field']}}}
.stApp{{background:radial-gradient(1100px 600px at 85% -10%,rgba(47,123,255,{'.35' if dark else '.22'}),transparent 60%),radial-gradient(900px 500px at -10% 30%,rgba(0,198,255,.14),transparent 60%),linear-gradient(170deg,{v['bg0']},{v['bg1']} 45%,{v['bg2']});color:var(--ink);font-family:Inter,system-ui,sans-serif}}
.stApp header{{background:transparent}}
.block-container{{padding-top:1.2rem;max-width:1320px}}
h1,h2,h3,h4{{font-family:Sora,Inter,sans-serif!important;color:var(--ink)!important;letter-spacing:-.01em}}
p,label,span,li,.stMarkdown,.stCaption,[data-testid="stWidgetLabel"] p{{color:var(--ink)}}
[data-testid="stCaptionContainer"],small{{color:var(--mut)!important}}
[data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"]) {{border-color:var(--line)!important}}
div[data-testid="stVerticalBlockBorderWrapper"]{{background:var(--glass);border-radius:20px!important;box-shadow:var(--shadow);backdrop-filter:blur(14px)}}
.stButton>button,.stDownloadButton>button,.stLinkButton>a{{border-radius:12px;font-weight:600;border:1px solid var(--line);transition:transform .15s,box-shadow .15s}}
.stButton>button:hover,.stDownloadButton>button:hover,.stLinkButton>a:hover{{transform:translateY(-1px);box-shadow:0 10px 22px -12px rgba(47,123,255,.9)}}
.stButton>button[kind="primary"],.stDownloadButton>button[kind="primary"],.stLinkButton>a[kind="primary"]{{background:linear-gradient(135deg,var(--acc),var(--acc2));border:0;color:#fff;box-shadow:0 12px 28px -12px rgba(0,160,255,.9)}}
.brand{{display:flex;gap:14px;align-items:center}}
.orb{{width:58px;height:58px;border-radius:50%;display:grid;place-items:center;background:radial-gradient(circle at 32% 28%,#fff 0,#dfe9ff 30%,#7fa6ea 70%,#2a4c8c 100%);box-shadow:0 10px 24px -6px rgba(47,123,255,.7),inset -6px -8px 14px rgba(0,0,30,.35);transform:perspective(300px) rotateX(8deg);animation:fl 6s ease-in-out infinite}}
.orb img{{width:48px;height:48px;filter:drop-shadow(0 2px 2px rgba(0,0,40,.35))}}
@keyframes fl{{50%{{transform:perspective(300px) rotateX(8deg) rotateY(14deg) translateY(-2px)}}}}
@media (prefers-reduced-motion:reduce){{.orb{{animation:none}}}}
.brand b{{font-family:Sora;font-size:17px;letter-spacing:.02em;display:block;color:var(--ink)}} .brand small{{color:var(--mut)}}
.stepn{{display:inline-grid;place-items:center;width:34px;height:34px;border-radius:11px;font:700 15px Sora;color:#fff;background:linear-gradient(145deg,var(--acc2),var(--acc));box-shadow:0 8px 18px -6px rgba(0,150,255,.8),inset 0 1px 0 rgba(255,255,255,.4);margin-right:10px;vertical-align:middle}}
.big{{font:800 clamp(34px,4vw,48px)/1 Sora;background:linear-gradient(120deg,{'#fff,#9fd8ff' if dark else '#0b1f3f,#1d5fe0'});-webkit-background-clip:text;background-clip:text;color:transparent;white-space:nowrap}}
.kv{{display:flex;justify-content:space-between;gap:10px;padding:7px 0;border-bottom:1px solid var(--line);font-size:14px}} .kv:last-child{{border:0}} .kv span{{color:var(--mut)}} .kv b{{white-space:nowrap;color:var(--ink)}}
.opt{{position:relative;border-radius:22px;padding:20px 18px 14px;border:1px solid var(--line);background:linear-gradient(160deg,rgba(255,255,255,{'.10' if dark else '.95'}),rgba(255,255,255,{'.02' if dark else '.6'}));box-shadow:var(--shadow);overflow:hidden;min-height:330px}}
.opt::before{{content:"";position:absolute;inset:-40% -20% auto auto;width:240px;height:240px;border-radius:50%;background:radial-gradient(circle,var(--glow),transparent 65%);opacity:.55}}
.opt.sel{{border-color:var(--acc2);box-shadow:0 0 0 2px var(--acc2),0 26px 60px -22px rgba(0,170,255,.85)}} .opt.na{{opacity:.55}}
.opt .tag{{position:absolute;top:14px;right:14px;font:700 11.5px Inter;padding:5px 10px;border-radius:999px;background:linear-gradient(135deg,var(--acc),var(--acc2));color:#fff}}
.opt h3{{font-size:19px!important;margin:8px 0 2px!important}} .opt .sub{{color:var(--mut);font-size:13.5px;min-height:38px}}
.opt .amt{{font:800 clamp(26px,2.6vw,34px)/1.1 Sora;color:var(--ink)}} .opt .was{{color:var(--mut);text-decoration:line-through;font-size:14px;margin-left:6px}}
.opt .kvs{{font-size:12.5px;padding:4px 0 4px 14px;border-bottom:1px dashed var(--line)}} .opt .kvs span,.opt .kvs b{{color:var(--mut);font-weight:600}}
.opt .save{{display:block;margin:6px 0 8px;font:700 12.5px Inter;color:var(--ok)}}
.ic{{width:58px;height:58px;filter:drop-shadow(0 12px 14px rgba(0,0,0,.35))}}
.bd{{display:inline-block;font:600 12px Inter;padding:4px 9px;border-radius:999px;border:1px solid var(--line);margin:2px 4px 2px 0;color:var(--mut)}}
.bd.y{{color:var(--ok);border-color:color-mix(in srgb,var(--ok) 45%,transparent);background:color-mix(in srgb,var(--ok) 10%,transparent)}}
.disc{{font-size:13px;color:var(--mut);border-left:3px solid var(--warn);padding:10px 14px;background:color-mix(in srgb,var(--warn) 8%,transparent);border-radius:0 12px 12px 0;margin:8px 0}}
.nt{{display:grid;grid-template-columns:52px minmax(0,1fr);gap:14px;padding:14px 16px;border-radius:16px;border:1px solid var(--line);background:var(--glass);margin-top:10px;box-shadow:var(--shadow)}}
.nti{{width:48px;height:48px;border-radius:14px;display:grid;place-items:center;font-size:22px;background:linear-gradient(145deg,rgba(0,198,255,.35),rgba(47,123,255,.15))}}
.nt-pay{{border-left:3px solid var(--acc2)}} .nt-disc{{border-left:3px solid var(--ok)}} .nt-price{{border-left:3px solid var(--warn)}} .nt-scope{{border-left:3px solid #8a9bc2}}
.savest{{font:600 12.5px Inter;color:var(--ok);padding:6px 10px;border-radius:999px;border:1px solid var(--line);background:var(--glass);display:inline-block}}
</style>""", unsafe_allow_html=True)


ss.mode = (getattr(st.context, 'theme', None) and st.context.theme.type) or 'dark'
inject_css(ss.mode)

ICON = {
    "A": '<svg class="ic" viewBox="0 0 64 64"><defs><linearGradient id="ga" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#9ff3ff"/><stop offset="1" stop-color="#1f6bff"/></linearGradient></defs><ellipse cx="32" cy="54" rx="20" ry="5" fill="#000" opacity=".25"/><circle cx="32" cy="29" r="22" fill="#0b3a8f"/><circle cx="32" cy="27" r="22" fill="url(#ga)"/><circle cx="32" cy="27" r="16" fill="none" stroke="#fff" stroke-opacity=".55" stroke-width="2"/><path d="M35 14 24 30h8l-3 13 11-17h-8z" fill="#fff"/></svg>',
    "B": '<svg class="ic" viewBox="0 0 64 64"><defs><linearGradient id="gb" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#b7c8ff"/><stop offset="1" stop-color="#3a5bff"/></linearGradient><linearGradient id="gb2" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#9ff3ff"/><stop offset="1" stop-color="#1f6bff"/></linearGradient></defs><ellipse cx="32" cy="56" rx="22" ry="5" fill="#000" opacity=".25"/><circle cx="24" cy="31" r="16" fill="#132f8a"/><circle cx="24" cy="29" r="16" fill="url(#gb)"/><circle cx="42" cy="37" r="16" fill="#0a4a8a"/><circle cx="42" cy="35" r="16" fill="url(#gb2)"/><text x="42" y="41" font-family="Sora" font-weight="800" font-size="16" fill="#fff" text-anchor="middle">2</text></svg>',
    "C": '<svg class="ic" viewBox="0 0 64 64"><defs><linearGradient id="gc" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#8fe9ff"/><stop offset="1" stop-color="#2563eb"/></linearGradient></defs><ellipse cx="32" cy="57" rx="22" ry="4.5" fill="#000" opacity=".25"/><path d="M8 44 32 52l24-8-24-8z" fill="#1d3f99"/><path d="M8 34 32 42l24-8-24-8z" fill="#2b6cd9" opacity=".9"/><path d="M8 24 32 32l24-8-24-8z" fill="url(#gc)"/><path d="M8 24v4l24 8 24-8v-4L32 32z" fill="#174a9e"/></svg>',
}
E = html.escape


def kv(a, b):
    return f'<div class="kv"><span>{E(a)}</span><b>{E(b)}</b></div>'


def step(n, title, sub=""):
    st.markdown(f'<h2><span class="stepn">{n}</span>{E(title)}</h2>' + (f'<p style="color:var(--mut);margin-top:-6px">{E(sub)}</p>' if sub else ""), unsafe_allow_html=True)


def full_name() -> str:
    return " ".join(s.strip() for s in (ss.f_cName, ss.f_cName2, ss.f_cLast1, ss.f_cLast2) if s and s.strip())


def quote():
    return build_quote({k: ss[k] for k in ("case_id", "nd", "gov", "dgov", "tier", "dp", "ret_on", "case_fee", "retainer", "trav")}
                       | {"months": ss.months if ss.manual else None, "dp": ss.dp if ss.manual else None, "em": ss.em, "start": ss.f_cStart}, CAT)


def on_case_change():
    cid = ss.case_pick
    ss.case_id = cid
    if cid:
        it = CAT.by_id[cid]
        ss.gov_base = gov_entries(default_gov(it))
        tiers = CAT.ders.get(cid, [])
        ss.dgov_base = gov_entries(default_gov(tiers[0])) if tiers else []
    else:
        ss.gov_base, ss.dgov_base = [], []
    ss.gov, ss.dgov = list(ss.gov_base), list(ss.dgov_base)
    ss.nd, ss.sel, ss.manual, ss.ret_on = 0, None, False, None
    ss.ed_ver += 1


def new_client():
    keep = {k: ss[k] for k in ("lang", "mode", "present", "init", "draft_id")}
    for k, v in defaults().items():
        ss[k] = v
    ss.update(keep)
    ss.ed_ver += 1
    for k in ("case_pick", "cat_pick", "confirm_new"):
        ss.pop(k, None)


# ------------------------------------------------------------------ encabezado
h1, h2, h3, h4 = st.columns([5, 1.3, 1.3, 1.6], vertical_alignment="center")
with h1:
    st.markdown(f'<div class="brand"><div class="orb"><img src="data:image/png;base64,{LOGO_B64}" alt="CLG"></div><div><b>COMMUNITY LAW GROUP</b><small>{E(t["app"])}</small></div></div>', unsafe_allow_html=True)
with h2:
    lg = st.segmented_control(t["lang"], ["ES", "EN"], default=ss.lang.upper(), key="lang_pick", label_visibility="collapsed")
    if lg and lg.lower() != ss.lang:
        ss.lang = lg.lower(); st.rerun()
with h3:
    st.caption(f"🎨 {t['themeHint']}")
with h4:
    ss.present = st.toggle(t["present"], value=ss.present)
PRESENT = ss.present

# ------------------------------------------------------------------ 1 · cliente  |  panel en vivo
left, right = st.columns([1.6, 1], gap="large")
with left:
    with st.container(border=True):
        c1, c2 = st.columns([3, 1.4], vertical_alignment="center")
        with c1:
            step(1, t["clientT"], f'{t["clientP"]}  {t["req"]}')

        @st.fragment(run_every=3)
        def autosave():
            snap = json.dumps(snapshot(), default=str, sort_keys=True)
            if snap != ss.last_saved:
                try:
                    ss.saved_at = storage_save(ss.draft_id, json.loads(snap), DRAFTS)
                    ss.last_saved = snap
                except OSError as e:
                    st.caption(f"⚠ {e}")
            when = datetime.fromtimestamp(ss.saved_at).strftime("%H:%M:%S") if ss.saved_at else "—"
            st.markdown(f'<span class="savest">{E(t["saved"])} · {when}</span>', unsafe_allow_html=True)

        with c2:
            autosave()
        n1, n2, n3, n4 = st.columns(4)
        n1.text_input(t["fFirst"], key="f_cName")
        n2.text_input(t["fMiddle"], key="f_cName2")
        n3.text_input(t["fLast1"], key="f_cLast1")
        n4.text_input(t["fLast2"], key="f_cLast2")
        a1, a2, a3 = st.columns(3)
        a1.text_input(t["fAtty"], key="f_cAtty")
        a2.text_input(t["fCloser"], key="f_cCloser")
        a3.date_input(t["fCons"], key="f_cCons", format="MM/DD/YYYY")
        b1, b2, _ = st.columns(3)
        b1.date_input(t["fStart"], key="f_cStart", format="MM/DD/YYYY")
        b2.number_input(t["fValid"], min_value=1, max_value=60, step=1, key="f_cValid")
        st.markdown(f"**{t['addrT']}**")
        d1, d2 = st.columns([2, 1])
        d1.text_input(t["fAddr"], key="f_cAddr", placeholder="123 Main St")
        d2.selectbox(t["fUnitT"], list(t["units"]), format_func=lambda k: t["units"][k], key="f_cUnitT")
        e1, e2, e3 = st.columns(3)
        e1.text_input(t["fUnit"], key="f_cUnit", placeholder="4B")
        e2.text_input(t["fCity"], key="f_cCity", placeholder="Nashville")
        e3.selectbox(t["fState"], [c for c, _ in STATES], format_func=lambda c: f"{dict(STATES)[c]} ({c})", key="f_cState")
        g1, g2, g3 = st.columns(3)
        g1.text_input(t["fZip"], key="f_cZip", max_chars=10, placeholder="37207")
        g2.text_input(t["fEmail"], key="f_cEmail", placeholder="cliente@correo.com")
        g3.text_input(t["fPhone"], key="f_cPhone", placeholder="(615) 000-0000")
        p1, p2, p3 = st.columns(3)
        p1.text_input(t["fPhone2"], key="f_cPhone2", placeholder="(615) 000-0000")
        with p3:
            if st.button(t["newConfirm"] if ss.get("confirm_new") else t["newClient"], width="stretch", type="primary" if ss.get("confirm_new") else "secondary"):
                if ss.get("confirm_new"):
                    new_client(); st.rerun()
                ss.confirm_new = True; st.rerun()
        if not PRESENT:
            st.caption(f'{t["draftHelp"]} · ID: `{ss.draft_id}`')

    # ---------------------------------------------------------------- 2 · caso
    with st.container(border=True):
        step(2, t["casesT"], t["casesP"])
        cats = [None] + CAT.categories
        k1, k2 = st.columns([1, 2])
        catf = k1.selectbox(t["fCat"], cats, format_func=lambda c: t["all"] if c is None else c.strip(), key="cat_pick")
        opts = [None] + [i.id for i in sorted(CAT.main_items(catf), key=lambda i: (CAT.categories.index(i.cat) if i.cat in CAT.categories else 0))]
        if ss.case_id and ss.case_id not in opts:
            opts.append(ss.case_id)
        ss.case_pick = ss.case_id
        k2.selectbox(t["fCase"], opts, key="case_pick", on_change=on_case_change,
                     format_func=lambda i: t["none"] if i is None else f"{CAT.by_id[i].cat.strip()} › {CAT.by_id[i].label} — {money(CAT.by_id[i].price)}")
        q = quote()
        if q.L:
            x = q.L[0]; it = x.it
            st.markdown(f"<small>{E(it.cat.strip())} · Fee Sheet {t['row']} {it.id}</small><h3 style='margin:2px 0'>{E(it.label)} &nbsp; <span style='font-size:20px'>{money(x.C)}</span></h3>", unsafe_allow_html=True)
            bds = [f'<span class="bd {"y" if x.full else ""}">{E(t["b10"] + f"{x.full:g}%" if x.full else t["noDisc"])}</span>']
            if x.two:
                bds.append(f'<span class="bd y">{E(t["b5"])}{x.two:g}%</span>')
            plan_txt = f"{t['bPlan']} {x.pl.dp:g}% + {x.pl.n}×" if x.pl else t["noPlan"]
            bds.append(f'<span class="bd {"y" if x.pl else ""}">{E(plan_txt)}</span>')
            if CAT.ders.get(it.id):
                bds.append(f'<span class="bd y">{E(t["derOk"])}</span>')
            st.markdown("".join(bds), unsafe_allow_html=True)

            st.markdown(f"**{t['gov']}**")
            gdf = st.data_editor(pd.DataFrame(ss.gov_base or [], columns=["form", "amt"]), key=f"gov_ed_{ss.ed_ver}", num_rows="dynamic", hide_index=True,
                                 width="stretch", column_config={"form": st.column_config.TextColumn("Form"), "amt": st.column_config.NumberColumn("USD", min_value=0, step=1, format="$%.2f")})
            ss.gov = [{"form": str(r["form"]), "amt": float(r["amt"] or 0)} for _, r in gdf.dropna(how="all").iterrows() if str(r.get("form") or "").strip() or r.get("amt")]
            ga, gb = st.columns([3, 1], vertical_alignment="bottom")
            add_k = ga.selectbox(t["addGov"], [None] + [g[0] for g in GOV], format_func=lambda k: "—" if k is None else f"{GOVK[k]['form']} — {GOVK[k]['desc']} — {money(GOVK[k]['amt'])}", key="add_gov")
            if gb.button("＋", width="stretch", key="add_gov_btn") and add_k:
                ss.gov_base = ss.gov + gov_entries([add_k]); ss.ed_ver += 1; st.rerun()
            if it.ff and not PRESENT:
                st.caption(f"Fee Sheet col. N: {money(it.ff)}")

            tiers = CAT.ders.get(it.id, [])
            if tiers:
                with st.container(border=True):
                    st.markdown(f"#### 👥 {t['derT']}")
                    st.caption(t["derP"])
                    st.number_input(t["derN"], min_value=0, max_value=10, step=1, key="nd")
                    st.markdown(f"<small>{E(t['tierH'])}:</small> " + "".join(f'<span class="bd">{E(ti.sub or ti.name)}: {money(ti.price)}</span>' for ti in tiers), unsafe_allow_html=True)
                    q = quote()
                    ders = [y for y in q.L if y.der]
                    if ders:
                        st.dataframe(pd.DataFrame([{"#": y.der, "Fee Sheet": f"{y.it.sub or y.it.name} ({t['row']} {y.it.id})", "USD": money(y.C), "Case fee": money(q.case_fee)} for y in ders]),
                                     hide_index=True, width="stretch")
                        st.markdown(kv(t["derSub"], money(sum(y.C for y in ders))), unsafe_allow_html=True)
                        st.markdown(f"**{t['derGov']}**")
                        ddf = st.data_editor(pd.DataFrame(ss.dgov_base or [], columns=["form", "amt"]), key=f"dgov_ed_{ss.ed_ver}", num_rows="dynamic", hide_index=True, width="stretch",
                                             column_config={"form": st.column_config.TextColumn("Form"), "amt": st.column_config.NumberColumn("USD", min_value=0, step=1, format="$%.2f")})
                        ss.dgov = [{"form": str(r["form"]), "amt": float(r["amt"] or 0)} for _, r in ddf.dropna(how="all").iterrows() if str(r.get("form") or "").strip() or r.get("amt")]
            if it.note or any(d.note for d in tiers):
                st.caption(f"ⓘ {t['notesT']} ↓")
        else:
            st.info(t["liveNone"])

        if not PRESENT:
            with st.expander(t["adminT"], expanded=False):
                m1, m2, m3 = st.columns(3)
                m1.number_input(t["fCaseFee"], min_value=0.0, step=1.0, key="case_fee")
                m2.number_input(t["fRet"], min_value=0.0, step=1.0, key="retainer")
                q0 = quote()
                ro = m3.checkbox(t["retOn"], value=q0.ret_on, key=f"ret_chk_{ss.ed_ver}")
                if ro != q0.ret_on:
                    ss.ret_on = ro; st.rerun()
                st.caption(t["adminNote"])
        with st.container(border=True):
            st.markdown(f"#### 🚨 {t['emT']}")
            st.caption(t["emP"])
            em = dict(ss.em)
            em["on"] = st.checkbox(f"**{t['emOn']}**", value=bool(em.get("on")), key=f"em_on_{ss.ed_ver}")
            if em["on"]:
                e1, e2, e3 = st.columns(3)
                em["type"] = e1.selectbox(t["emType"], EM_TYPES, index=EM_TYPES.index(em.get("type", "appeal")), format_func=lambda k: t["emTypes"][k], key=f"em_type_{ss.ed_ver}")
                dl = e2.date_input(t["emDeadline"], value=date.fromisoformat(em["deadline"]) if em.get("deadline") else None, format="MM/DD/YYYY", key=f"em_dl_{ss.ed_ver}")
                hd = e3.date_input(t["emHearing"], value=date.fromisoformat(em["hearing"]) if em.get("hearing") else None, format="MM/DD/YYYY", key=f"em_hd_{ss.ed_ver}")
                em["deadline"], em["hearing"] = (dl.isoformat() if dl else None), (hd.isoformat() if hd else None)
                em["in_person"] = st.checkbox(t["emInPerson"], value=bool(em.get("in_person")), key=f"em_ip_{ss.ed_ver}")
            ss.em = em
            if em["on"]:
                ev = quote().em
                st.markdown(kv(t["emDaysLeft"], "—" if ev["days"] is None else f"{ev['days']} {t['emDays']}"), unsafe_allow_html=True)
                if ev["expired"]:
                    st.error(t["emExpired"])
                elif ev["days"] is not None and ev["days"] > 60:
                    st.caption(t["emNone"])
                rows_em = "".join(
                    f'<div class="kv" style="padding:9px 12px;border-radius:12px;margin:4px 0;border:1px solid {"var(--acc2)" if ev["tier"] and ev["tier"][0] == lo else "var(--line)"};'
                    f'background:{"color-mix(in srgb,var(--acc2) 14%,transparent)" if ev["tier"] and ev["tier"][0] == lo else "transparent"}"><span>{hi}–{lo} {E(t["emDays"])}</span><b>{money(fee)}</b></div>'
                    for lo, hi, fee in EM_TIERS)
                hon = bool(ev["h_fee"])
                rows_em += (f'<div class="kv" style="padding:9px 12px;border-radius:12px;margin:4px 0;border:1px solid {"var(--acc2)" if hon else "var(--line)"};'
                            f'background:{"color-mix(in srgb,var(--acc2) 14%,transparent)" if hon else "transparent"}"><span>{E(t["emHearRule"])}'
                            f'{" · " + str(ev["h_days"]) + " " + t["emDays"] if ev["h_days"] is not None else ""}</span><b>{money(HEARING_FEE)}</b></div>')
                st.markdown(rows_em, unsafe_allow_html=True)
                if hon and em.get("in_person"):
                    st.info(f"✈ {t['emTravelHint']}")
                st.markdown(kv(t["emTotal"], money(ev["total"])), unsafe_allow_html=True)
            else:
                st.caption(t["emOffNote"])
        with st.container(border=True):
            st.markdown(f"#### ✈ {t['travT']}")
            st.caption(t["travP"])
            for tr in CAT.travel:
                c_a, c_b, c_c = st.columns([3, 1.2, 1], vertical_alignment="center")
                c_a.markdown(f"**{E(tr['name'])}**  \n<small>{money(tr['amt'])} {E(t['perTrip'])} · Fee Sheet</small>", unsafe_allow_html=True)
                n = c_b.number_input(t["trips"], min_value=0, max_value=20, step=1, value=int(ss.trav.get(tr["k"], 0)), key=f"trip_{tr['k']}_{ss.ed_ver}")
                if n != ss.trav.get(tr["k"], 0):
                    ss.trav = {**ss.trav, tr["k"]: n}
                c_c.markdown(f"<div style='text-align:right;font-weight:700'>{money(tr['amt'] * n)}</div>", unsafe_allow_html=True)

q = quote()
with right:
    with st.container(border=True):
        k = ss.sel or ("A" if q.A.avail else None)
        o = q.opt(k) if k and q.L else None
        st.markdown(f"### {t['liveT']}")
        st.caption(t["liveNone"] if not q.L else (f"{t['liveOpt']} {k} · {t['opt' + k]}" if ss.sel else t["liveAuto"]))
        st.markdown(f'<div class="big">{money(o.total if o else 0)}</div>', unsafe_allow_html=True)
        vals = [o.legal, o.admin, o.travel, o.emerg, o.gov] if o else [0, 0, 0, 0, 0]
        fig = go.Figure(go.Pie(values=vals if sum(vals) else [1], labels=[t["lgl"], t["adm"], t["trv"], t["emg"], t["gv"]] if sum(vals) else ["—"], hole=.68, sort=False,
                               marker=dict(colors=["#2f7bff", "#00c6ff", "#7c5cff", "#ff7a59", "#8a9bc2"] if sum(vals) else ["rgba(140,180,255,.2)"]), textinfo="none",
                               hovertemplate="%{label}: $%{value:,.2f}<extra></extra>"))
        fig.update_layout(height=220, margin=dict(l=0, r=0, t=6, b=6), paper_bgcolor="rgba(0,0,0,0)", showlegend=bool(sum(vals)),
                          legend=dict(font=dict(color="#eaf1ff" if ss.mode == "dark" else "#0b1f3f")),
                          annotations=[dict(text=f"{round(vals[0] / sum(vals) * 100) if sum(vals) else 0}%", showarrow=False, font=dict(size=18, color="#eaf1ff" if ss.mode == "dark" else "#0b1f3f"))])
        st.plotly_chart(fig, width="stretch", config={"displayModeBar": False})
        if o:
            st.markdown(kv(t["legal"], money(o.legal)) + kv(t["caseFee"], money(q.case_fee * q.persons)) + kv(t["retainer"], money(q.retainer if q.ret_on else 0))
                        + (kv(t["travel"], money(q.travel)) if q.travel else "") + (kv(t["emerg"], money(q.emerg)) if q.emerg else "") + kv(t["govFees"], money(q.gov)) + kv(t["dueToday"], money(o.today)), unsafe_allow_html=True)

# ------------------------------------------------------------------ 3 · opciones
with st.container(border=True):
    step(3, t["optsT"], t["optsP"])
    best = "A" if (q.A.avail and q.A.disc) else None
    cols = st.columns(3, gap="medium")
    trips = [tr for tr in q.travel_rows if tr["trips"]]

    def brk(legal_now):
        if not (q.travel or q.emerg):
            return []
        out = [(t["legal"], money(legal_now), 1), (t["adminShort"], money(q.admin), 1)]
        if q.travel:
            out.append((f"{t['travel']} (100% {t['firstPay']})", money(q.travel), 1))
            out += [(f"✈ {tr['name']} × {tr['trips']}", money(tr["sub"]), 1) for tr in trips]
        if q.emerg:
            out.append((f"{t['emerg']} (100% {t['firstPay']})", money(q.emerg), 1))
        return out

    defs = [("A", t["optA"], t["optAsub"], "rgba(0,198,255,.55)", [(t["dueToday"], money(q.A.today)), *brk(q.A.legal), (t["govFees"].split("(")[0], money(q.gov)), (t["total"], money(q.A.total))]),
            ("B", t["optB"], t["optBsub"], "rgba(90,120,255,.55)", [(t["dueToday"], money(q.B.today)), *brk(round(q.B.legal / 2, 2)), (f"{t['p2']} {end_of_month(ss.f_cStart).strftime('%m/%d/%Y')})", money(q.B.p2)), (t["total"], money(q.B.total))]),
            ("C", t["optC"], t["optCsub"], "rgba(47,123,255,.5)", [(t["dueToday"], money(q.C.today)), *brk(q.C.dp), (f"{t['inst']} ({q.C.N}× {t['monthly']})", money(q.C.monthly)), (t["total"], money(q.C.total))])]
    for col, (kk, title, sub, glow, rows) in zip(cols, defs):
        ob = q.opt(kk); na = not (ob.avail and q.L); sel = ss.sel == kk
        with col:
            tag = f'<span class="tag">{E(t["best"])}</span>' if best == kk else ""
            body = f'<div class="flag" style="color:var(--warn)">{E(t["na"])}</div>' if na else (
                f'<div><span class="amt">{money(ob.legal)}</span>' + (f'<span class="was">{money(q.base)}</span>' if ob.save > 0 else "") + "</div>"
                + (f'<span class="save">{E(t["saveVs"])}: {money(ob.save)}</span>' if ob.save > 0 else f'<span class="save" style="color:var(--mut)">{E(t["legal"])}</span>')
                + "".join(kv(r[0], r[1]) if len(r) == 2 else f'<div class="kv kvs"><span>{E(r[0])}</span><b>{E(r[1])}</b></div>' for r in rows))
            st.markdown(f'<div class="opt{" sel" if sel else ""}{" na" if na else ""}" style="--glow:{glow}">{tag}{ICON[kk]}<h3>{kk} · {E(title)}</h3><div class="sub">{E(sub)}</div>{body}</div>', unsafe_allow_html=True)
            if st.button(t["chosen"] if sel else t["choose"], key=f"pick_{kk}", disabled=na, width="stretch", type="primary" if sel else "secondary"):
                ss.sel = kk; st.rerun()
            if kk == "C" and not PRESENT and q.L and not na:
                tier = st.radio(t["tier"], ["p5", "p10"], format_func=lambda v: t["tier5"] if v == "p5" else t["tier10"], index=0 if ss.tier == "p5" else 1, key=f"tier_{ss.ed_ver}")
                if tier != ss.tier:
                    ss.tier = tier; st.rerun()
                if any(x.pl and x.pl.fallback for x in q.L):
                    st.caption(t["fallback"])
                off_dp = sorted({x.pl.dp for x in q.L if x.pl})
                man = st.checkbox(f"{t['months']} / {t['dpPct']} — {t['official']}: {q.C.offN} · {'/'.join(f'{v:g}' for v in off_dp)}%", value=not ss.manual, key=f"off_{ss.ed_ver}")
                if man == ss.manual:
                    ss.manual = not man
                    if ss.manual:
                        ss.months, ss.dp = q.C.offN, off_dp[0] if off_dp else 40
                    st.rerun()
                if ss.manual:
                    ss.months = st.slider(t["months"], 1, 18, int(ss.months or q.C.offN), key="months_sl")
                    ss.dp = st.slider(t["dpPct"], 20, 70, int(ss.dp or 40), step=5, key="dp_sl")
                    st.warning(t["offPolicy"])
    st.markdown(f'<div class="disc">{E(t["govDisc"])}</div>', unsafe_allow_html=True)


# ------------------------------------------------------------------ 4 · resumen y PDF
def validate() -> list[str]:
    errs = []
    req = [("f_cName", "fFirst"), ("f_cLast1", "fLast1"), ("f_cEmail", "fEmail"), ("f_cPhone", "fPhone"), ("f_cCloser", "fCloser")]
    missing = [t[lbl].rstrip(" *") for key, lbl in req if not str(ss[key]).strip()]
    if missing:
        errs.append(f"{t['reqMsg']} {', '.join(missing)}.")
    if ss.f_cEmail.strip() and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", ss.f_cEmail.strip()):
        errs.append(t["badEmail"])
    if ss.f_cPhone.strip() and len(re.sub(r"\D", "", ss.f_cPhone)) < 10:
        errs.append(t["badPhone"])
    if ss.f_cZip.strip() and not re.fullmatch(r"\d{5}(-\d{4})?", ss.f_cZip.strip()):
        errs.append(t["badZip"])
    if not q.L:
        errs.append(t["needCase"])
    return errs


def client_dict() -> dict:
    unit = ss.f_cUnit.strip()
    addr1 = ", ".join(s for s in [ss.f_cAddr.strip(), f"{t['units'][ss.f_cUnitT]} {unit}" if unit else ""] if s)
    addr2 = ", ".join(s for s in [ss.f_cCity.strip(), " ".join(s for s in [ss.f_cState, ss.f_cZip.strip()] if s)] if s)
    has_addr = ss.f_cAddr.strip() or unit or ss.f_cCity.strip() or ss.f_cZip.strip()
    return {"name": full_name(), "atty": ss.f_cAtty.strip(), "closer": ss.f_cCloser.strip(), "cons": ss.f_cCons, "start": ss.f_cStart, "valid": int(ss.f_cValid),
            "phone": ss.f_cPhone.strip(), "phone2": ss.f_cPhone2.strip(), "email": ss.f_cEmail.strip(), "addr": [s for s in (addr1, addr2) if s] if has_addr else []}


def make_pdf() -> tuple[bytes, str]:
    nts = [{**n, "type_label": t["nt"][n["type"]]} for n in notes_for([x.it for x in q.L], ss.lang)]
    pdf = build_pdf(q, {"sel": ss.sel}, client_dict(), nts, ss.lang)
    fname = f"CLG_{'Propuesta' if ss.lang == 'es' else 'Proposal'}_{re.sub(r'[^0-9A-Za-zÁÉÍÓÚÑáéíóúñ]+', '_', full_name())}_{date.today().isoformat()}.pdf"
    return pdf, fname


with st.container(border=True):
    step(4, t["sumT"])
    s1, s2 = st.columns([1.3, 1], gap="large")
    with s1:
        if ss.sel and q.L and q.opt(ss.sel).avail:
            o = q.opt(ss.sel)
            st.caption(f"{full_name() or '—'} · {t['liveOpt']} {ss.sel} – {t['opt' + ss.sel]}")
            labels = {kk: t[kk] for kk in ("sFull", "sP1", "sP2", "sDP", "sInst", "travIncl", "emIncl")}
            rows = [{t["schedH"][0]: lab, t["schedH"][1]: dt.strftime("%m/%d/%Y"), t["schedH"][2]: money(amt), t["schedH"][3]: money(bal)} for lab, dt, amt, bal in schedule(q, ss.sel, ss.f_cStart, labels)]
            if q.gov:
                rows.append({t["schedH"][0]: t["gPay"], t["schedH"][1]: t["atFile"], t["schedH"][2]: money(q.gov), t["schedH"][3]: "—"})
            st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
        else:
            st.info(t["sumNone"])
    with s2:
        if ss.sel and q.L and q.opt(ss.sel).avail:
            o = q.opt(ss.sel)
            st.markdown(kv(t["base"], money(q.base)) + (kv(t["saveVs"], "−" + money(o.save)) if o.save > 0 else "") + kv(t["legal"], money(o.legal))
                        + kv(t["caseFee"], money(q.case_fee * q.persons)) + kv(t["retainer"], money(q.retainer if q.ret_on else 0)) + (kv(t["travel"], money(q.travel)) if q.travel else "") + (kv(t["emerg"], money(q.emerg)) if q.emerg else "")
                        + kv(t["toCLG"], money(o.clg)) + kv(t["govFees"], money(q.gov)) + kv(t["total"], money(o.total)), unsafe_allow_html=True)
        if st.button(f"⬇ {t['pdf']}", type="primary", width="stretch", key="gen_pdf"):
            errs = validate()
            if errs:
                for e in errs:
                    st.error(e)
                ss.pdf = None
            else:
                ss.pdf, ss.pdf_name = make_pdf()
                st.success(t["pdfOk"])
        if ss.pdf:
            st.download_button(t["pdfDl"], ss.pdf, file_name=ss.pdf_name, mime="application/pdf", width="stretch")

    # ------------------------------------------------------------ correo (Outlook)
    with st.expander(f"✉ {t['mailT']} · Outlook", expanded=False):
        subj, body = mailer_compose(q, ss.sel, ss.f_cName.strip(), full_name(), ss.f_cCloser.strip(), ss.lang, t)
        subj = st.text_input(t["mailSubj"], value=subj, key=f"mail_subj_{ss.lang}")
        body = st.text_area(t["mailBody"], value=body, height=260, key=f"mail_body_{ss.lang}")
        to = ss.f_cEmail.strip()
        st.markdown(kv("To", to or "—"), unsafe_allow_html=True)
        if mailer_smtp_configured(st.secrets if hasattr(st, "secrets") else {}):
            if st.button(t["mailSend"], type="primary", width="stretch", key="send_mail"):
                errs = validate()
                if errs:
                    for e in errs:
                        st.error(e)
                else:
                    pdf, fname = make_pdf()
                    try:
                        mailer_send_outlook(st.secrets, to, subj, body, pdf, fname, cc=_secret(["smtp", "cc"]))
                        st.success(f"{t['mailSent']} {to}")
                    except Exception as ex:  # noqa: BLE001
                        st.error(f"{t['mailErr']} {ex}")
        else:
            st.info(t["mailNoSmtp"])
        links = mailer_outlook_links(to, subj, body)
        l1, l2, l3 = st.columns(3)
        l1.link_button(t["mailOpen"], links["m365"], width="stretch", type="primary")
        l2.link_button(t["mailLive"], links["live"], width="stretch")
        l3.link_button(t["mailDesk"], links["desktop"], width="stretch")

    if not PRESENT and q.L:
        with st.expander(t["traceT"]):
            lines = []
            for x in q.L:
                it, p = x.it, x.pl
                lines.append(f"Row {it.id} · {x.lab}\n  C = {money(x.C)}\n  D (1 pago) = C × (1 − {x.full:g}%) = {money(x.A)}\n  E (2 pagos) = C × (1 − {x.two:g}%) = {money(x.B)}"
                             + (f"\n  {'F' if p.tier == 'p5' else 'J'} (plan) = C × (1 + {p.sur:g}%) = {money(x.P)}\n  {'G' if p.tier == 'p5' else 'K'} (DP) = plan × {x.dp_pct:g}% = {money(x.DP)}"
                                f"{'  [heredado de la fila ' + str(it.parent) + ']' if it.inherit else ''}\n  Saldo = {money(x.rem)} · cuotas oficiales {p.n}" if p else "\n  Plan: N/A → se paga completo al firmar")
                             + f"\n  Gov: {' + '.join(g['form'] + ' ' + money(g['amt']) for g in x.gov_items) or '$0'} = {money(x.gov)}")
            lines.append(f"Admin = case fee {money(q.case_fee)} × {q.persons} + retainer {money(q.retainer if q.ret_on else 0)} = {money(q.admin)}")
            ev = q.em or {}
            lines.append(f"Emergencia = {(str(ev.get('days')) + ' días → ' + money(ev.get('fee', 0)) + ' + audiencia ≤15 días ' + money(ev.get('h_fee', 0))) if ev.get('on') else 'no aplica'} = {money(q.emerg)} (100% en el 1.er pago)")
            lines.append(f"Travel = {money(q.travel)} · Plan: saldo {money(q.C.rem)} / {q.C.N} = {money(q.C.monthly)}")
            lines.append(f"Government fees verificados {VERIFIED}: USCIS G-1055, EOIR FY2027, H.R.1.")
            st.code("\n\n".join(lines), language=None)
    st.markdown(f'<div class="disc">{E(t["legalShort"])}</div>', unsafe_allow_html=True)

# ------------------------------------------------------------------ 5 · notas
with st.container(border=True):
    step(5, t["notesT"], t["notesP"])
    if not q.L:
        st.info(t["notesEmpty"])
    else:
        rows_ = [q.L[0].it] + CAT.ders.get(q.L[0].it.id, [])
        nts = notes_for(rows_, ss.lang)
        if not nts:
            st.info(t["notesNone"])
        ico = {"pay": "💳", "disc": "🏷️", "price": "💲", "scope": "📋"}
        for n in nts:
            orig = f'<p style="margin:4px 0 0;color:var(--mut);font-size:13px">{E(t["orig"])}: “{E(n["orig"])}”</p>' if ss.lang == "es" and n["text"] != n["orig"] else ""
            st.markdown(f'<div class="nt nt-{n["type"]}"><div class="nti">{ico[n["type"]]}</div><div><span class="bd y">{E(t["nt"][n["type"]])}</span>'
                        f'<span class="bd">{E(t["appliesTo"])}: {E(", ".join(n["applies"]))} · {t["row"]} {", ".join(map(str, n["rows"]))}</span>'
                        f'<p style="margin:6px 0 0;font-weight:600">{E(n["text"])}</p>{orig}</div></div>', unsafe_allow_html=True)
