import streamlit as st

st.set_page_config(page_title='LC Bill PDF Corrector V5.2', layout='wide')
st.sidebar.title('LC Bill PDF Corrector')
st.sidebar.caption('V5.2')
page = st.sidebar.radio('Page', ['Invoice PDF Review', 'AXIS Template Generator'])
if page == 'Invoice PDF Review':
    from pdf_page import render
    render()
else:
    from template_page import render
    render()
