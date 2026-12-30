"""Presentation-only Tokyo night theme. No data processing or network calls."""
from base64 import b64encode
from pathlib import Path

import streamlit as st


def render_tokyo_header() -> None:
    asset = Path(__file__).resolve().parent / "assets" / "tokyo-night.webp"
    image = ""
    if asset.is_file():
        image = f", url(data:image/webp;base64,{b64encode(asset.read_bytes()).decode('ascii')})"

    st.markdown(
        f"""
        <style>
        .stApp {{
            background: radial-gradient(ellipse at top right, #28233C 0%, #0D1122 44%, #0D1122 100%);
        }}
        [data-testid="stHeader"] {{
            background: rgba(13,17,34,.92);
        }}
        .block-container {{
            max-width: 1280px;
            padding-top: 3.5rem;
            padding-bottom: 3rem;
        }}
        .tokyo-hero {{
            box-sizing: border-box;
            min-height: 260px;
            display: flex;
            align-items: center;
            padding: clamp(1.4rem, 4vw, 3.5rem);
            margin: .25rem 0 1.3rem;
            isolation: isolate;
            border: 1px solid #514365;
            border-radius: 22px;
            background: linear-gradient(90deg, rgba(10,13,29,.97) 0%, rgba(15,17,36,.91) 35%, rgba(26,18,45,.30) 72%, rgba(26,18,45,.12) 100%){image};
            background-color: #27233F;
            background-size: cover;
            background-position: center;
            box-shadow: 0 16px 44px rgba(0,0,0,.25);
        }}
        .tokyo-hero h1 {{
            font-family: Georgia, "Times New Roman", serif;
            font-weight: 600;
            font-size: clamp(2rem, 4vw, 3.5rem);
            line-height: 1.08;
            letter-spacing: -0.025em;
            max-width: 650px;
            margin: 0 0 .65rem;
            padding: 0;
            color: #F8F5FF;
            text-shadow: 0 2px 14px #0D1122;
        }}
        .tokyo-hero p {{
            max-width: 480px;
            font-size: .97rem;
            line-height: 1.6;
            margin: 0;
            color: #E2D9EC;
        }}
        .tokyo-hero-rule {{
            height: 3px;
            width: 68px;
            border-radius: 3px;
            margin-bottom: 1rem;
            background: linear-gradient(90deg, #DC91B5, #B4A7E8);
        }}
        [data-testid="stFileUploaderDropzone"] {{
            border: 1px dashed #62517D;
            border-radius: 14px;
            background-color: #191F37;
        }}
        [data-testid="stExpander"] {{
            border-color: #393854;
            border-radius: 12px;
        }}
        [data-testid="stExpander"] details {{
            background: #151A30;
            border-color: #393854;
            border-radius: 12px;
        }}
        [data-testid="stMetric"] {{
            background: #191F37;
            border: 1px solid #393854;
            border-radius: 14px;
            padding: .9rem 1.1rem;
        }}
        [data-testid="stDownloadButton"] button {{
            border-radius: 10px;
            font-weight: 650;
        }}
        [data-testid="stProgress"] [role="progressbar"] > div {{
            background: linear-gradient(90deg, #B4A7E8, #DC91B5);
        }}
        @media (max-width: 640px) {{
            .tokyo-hero {{ min-height: 220px; background-position: 63% center; }}
            .block-container {{ padding-top: 2.5rem; }}
        }}
        </style>
        <section class="tokyo-hero">
            <div>
                <div class="tokyo-hero-rule" aria-hidden="true"></div>
                <h1>SXM WIP Automation</h1>
                <p>Upload a WIP report to review SXM station counts and station breakdowns by product family.</p>
            </div>
        </section>
        """,
        unsafe_allow_html=True,
    )
