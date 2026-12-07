import io
import zipfile
from pathlib import Path
import streamlit as st

st.set_page_config(page_title='BSNL Invoice Processor V4.3', layout='centered')
st.title('BSNL Invoice Processor V4.3')
st.caption('Current charges only | First-page review PDFs')
st.info('Modified PDFs are review drafts, not official invoices or payment instructions.')

def clear_results():
    st.session_state.pop('results', None)

files = st.file_uploader('Upload one or multiple PDF invoices', type=['pdf'], accept_multiple_files=True, on_change=clear_results)
round_up = st.checkbox('Round up payable amount to the next whole rupee', value=False, on_change=clear_results)
st.caption('If unchecked, exact current charges including paise are used. Account Balance, tax and current charges remain exact, even when rounding is enabled.')
if st.button('Process PDFs', type='primary', disabled=not files):
    from processor import process
    results, errors = [], []
    progress = st.progress(0)
    for i, f in enumerate(files, 1):
        try:
            data, _ = process(f.getvalue(), round_up=round_up)
            name = f'{Path(f.name).stem}_REVIEW_DRAFT.pdf'
            if any(n == name for n, _ in results):
                name = f'{i:05d}_{name}'
            results.append((name, data))
        except Exception as exc:
            errors.append(f'{f.name}: {exc}')
        progress.progress(i / len(files))
    st.session_state['results'] = (results, errors, len(files))

if 'results' in st.session_state:
    results, errors, total = st.session_state['results']
    st.write(f'Processed successfully: {len(results)} / {total}')
    for error in errors:
        st.error(error)
    if len(results) == 1 and total == 1:
        name, data = results[0]
        st.download_button('Download processed PDF', data, name, 'application/pdf')
    elif results:
        output = io.BytesIO()
        with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:
            for name, data in results:
                archive.writestr(name, data)
        st.download_button('Download processed PDFs (ZIP)', output.getvalue(), 'BSNL_review_PDFs.zip', 'application/zip')
