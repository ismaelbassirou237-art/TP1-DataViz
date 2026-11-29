
import streamlit as st
import pandas as pd

st.title("TP1 - Dashboard - BASSIROU ISMAEL")
df = pd.DataFrame({"Mois": ["Jan","Fév","Mar","Avr","Mai","Juin"], "Ventes": [120,150,180,140,200,230]})
st.dataframe(df)
st.line_chart(df.set_index("Mois"))
st.bar_chart(df.set_index("Mois"))
