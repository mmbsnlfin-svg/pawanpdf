def render():
    import streamlit as st
    from axis_template import read_source,generate

    st.title('AXIS Template Generator')
    source=st.file_uploader('AXIS validated data (.xlsx)',type=['xlsx'],key='axis_source')
    sample=st.file_uploader('AXIS sample upload template (.xls or .xlsx)',type=['xls','xlsx'],key='axis_sample')
    mode=st.radio('Download format',['Combined .xls (all invoices)','Separate .xls per invoice (ZIP)'],key='axis_mode')
    if mode.startswith('Separate'):
        st.caption('Separate legacy XLS files take longer to generate; combined XLS is faster for large batches.')
    renumber=st.checkbox('Restart invoice line numbering at 1 for each invoice',value=False,key='axis_renumber')
    if source is None:return
    try:
        _,summary=read_source(source.getvalue())
    except Exception as exc:
        st.error(str(exc));return
    a,b,c=st.columns(3)
    a.metric('Invoices',len(summary));b.metric('Invoice lines',sum(x['Lines'] for x in summary));c.metric('Total incl. tax',f"₹{sum(x['Total amount'] for x in summary):,.2f}")
    st.dataframe(summary,hide_index=True,use_container_width=True)
    mismatches=sum(x['Tax rate review lines'] for x in summary)
    if mismatches:
        st.warning(f'{mismatches} line(s) have source tax amounts that differ from 9% CGST / 9% SGST. The sample uses 9.0 for both rates. Validated source amounts will be retained, not recalculated. Confirm before generation.')
    if any(x['Non-sequential'] for x in summary) and not renumber:
        st.warning('Some invoice line numbers do not start at 1 or are not continuous. Source numbers will be preserved unless you enable renumbering.')
    confirmed=st.checkbox('I have reviewed the source values and the sample tax-rate rule',value=False,key='axis_confirm') if mismatches else True
    # Bind downloads to current input bytes and options, preventing stale output.
    import hashlib
    key=(hashlib.sha256(source.getvalue()).hexdigest(),hashlib.sha256(sample.getvalue()).hexdigest() if sample else None,mode,renumber)
    if st.button('Generate template',type='primary',disabled=not sample or not confirmed,key='axis_generate'):
        st.session_state.pop('axis_output',None)
        try:
            with st.spinner('Preparing Excel template(s)…'):
                data,name,_=generate(source.getvalue(),sample.getvalue(),sample.name,'combined' if mode.startswith('Combined') else 'individual',renumber)
            st.session_state['axis_output']=(key,data,name)
        except Exception as exc:st.error(str(exc))
    result=st.session_state.get('axis_output')
    if result and result[0]==key and confirmed:
        _,data,name=result
        st.download_button('Download template(s)',data,name,'application/zip' if name.endswith('.zip') else 'application/vnd.ms-excel',key='axis_download')
