import streamlit as st

st.set_page_config(page_title="DBC Campaign Joining", layout="wide")
st.title("DBC – Campaign Joining")

marketplace = st.selectbox("Marketplace", ["Lazada", "Shopee"])
st.divider()

if marketplace == "Lazada":
    import lazada_campaign_page
    lazada_campaign_page.render()
else:
    import shopee_campaign_page
    shopee_campaign_page.render()
