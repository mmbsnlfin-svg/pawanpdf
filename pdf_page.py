def render():
    import io
    import zipfile
    from pathlib import Path
    import streamlit as st

    st.title('Invoice PDF Review')
    st.caption('Opening balance and current charges | Review PDFs')
    st.info('Modified PDFs are review drafts, not official invoices or payment instructions.')

    def clear_results():
        st.session_state.pop('results', None)

    files = st.file_uploader('Upload one or multiple PDF invoices', type=['pdf'], accept_multiple_files=True, on_change=clear_results)
    excel = st.file_uploader('Opening balances (optional Excel .xlsx)',type=['xlsx'],on_change=clear_results)
    st.caption('First worksheet: Invoice Number | Opening Balance. The balance is net of prior payments. Missing invoice numbers are skipped if Excel is supplied.')
    round_up = st.checkbox('Round up payable amount to the next whole rupee', value=False, on_change=clear_results)
    st.caption('Round-up applies only to payment fields and words. Account Balance, tax and current charges stay exact. A negative account balance is a credit; payment due is zero.')
    if st.button('Process PDFs', type='primary', disabled=not files):
        from processor import process
        from balances import load_balances
        opening_balances = None
        if excel is not None:
            try:
                opening_balances = load_balances(excel.getvalue())
            except Exception as exc:
                st.error(f'Opening balance Excel: {exc}')
                st.stop()
        results, errors, reconciliation = [], [], []
        progress = st.progress(0)
        for i, f in enumerate(files, 1):
            try:
                data, row = process(f.getvalue(), round_up=round_up, opening_balances=opening_balances)
                name = f'{Path(f.name).stem}_REVIEW_DRAFT.pdf'
                if any(n == name for n, _ in results):
                    name = f'{i:05d}_{name}'
                results.append((name, data))
                reconciliation.append(row)
            except Exception as exc:
                errors.append(f'{f.name}: {exc}')
            progress.progress(i / len(files))
        st.session_state['results'] = (results, errors, len(files), reconciliation)

    if 'results' in st.session_state:
        results, errors, total, reconciliation = st.session_state['results']
        st.write(f'Processed successfully: {len(results)} / {total}')
        for error in errors:
            st.error(error)
        if reconciliation:
            with st.expander('Calculation review'):
                st.dataframe(reconciliation, hide_index=True, use_container_width=True)
        if len(results) == 1 and total == 1:
            name, data = results[0]
            st.download_button('Download processed PDF', data, name, 'application/pdf')
        elif results:
            output = io.BytesIO()
            with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:
                for name, data in results:
                    archive.writestr(name, data)
            st.download_button('Download processed PDFs (ZIP)', output.getvalue(), 'BSNL_review_PDFs.zip', 'application/zip')
