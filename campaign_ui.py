import io
import streamlit as st, openpyxl


@st.cache_data(show_spinner=False)
def load(raw: bytes, data_only: bool):
    return openpyxl.load_workbook(io.BytesIO(raw), data_only=data_only)


def pick(label, options: dict, default_letter, col, allow_none=False):
    """Selectbox of {label: column letter}; preselects default_letter."""
    labels = (["(none)"] if allow_none else []) + list(options)
    idx = next((i for i, l in enumerate(labels) if options.get(l) == default_letter), 0)
    choice = col.selectbox(label, labels, index=idx)
    return None if choice == "(none)" else options[choice]


def sheet_pick(label, sheets, keywords, col, allow_none=False):
    """Selectbox of sheet names. Preselects, per keyword in order, an exact name match first, then a partial match."""
    labels = (["(none)"] if allow_none else []) + sheets
    idx = 0
    for kw in keywords:
        hit = next((i for i, s in enumerate(labels) if s.lower() == kw), None)
        if hit is None:
            hit = next((i for i, s in enumerate(labels) if kw in s.lower()), None)
        if hit is not None:
            idx = hit; break
    choice = col.selectbox(label, labels, index=idx)
    return None if choice == "(none)" else choice
