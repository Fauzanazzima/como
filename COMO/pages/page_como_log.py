
import streamlit as st
import pandas as pd
from app import *

def page_como_log(legend: pd.DataFrame) -> None:
    st.markdown(
        """
        <style>
            [data-testid="stTextInput"] input:disabled,
            [data-testid="stNumberInput"] input:disabled,
            textarea:disabled {
                background: linear-gradient(180deg, #b9f3c2 0%, #dff9e2 100%) !important;
                border: 2px solid #2f8f46 !important;
                box-shadow: inset 0 0 0 1px rgba(47, 143, 70, 0.28), 0 0 0 1px rgba(47, 143, 70, 0.15) !important;
                color: #145223 !important;
                -webkit-text-fill-color: #145223 !important;
                font-weight: 800 !important;
            }
            [data-testid="stTextInput"] input:disabled::placeholder,
            [data-testid="stNumberInput"] input:disabled::placeholder,
            textarea:disabled::placeholder {
                color: #145223 !important;
                opacity: 0.95 !important;
                font-weight: 800 !important;
            }
            [data-testid="stTextInput"] label,
            [data-testid="stNumberInput"] label,
            [data-testid="stDateInput"] label {
                font-weight: 600 !important;
                letter-spacing: 0.01em !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )
