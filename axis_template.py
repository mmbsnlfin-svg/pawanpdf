"""Convert validated AXIS rows into the supplied PO invoice-upload template."""
from collections import OrderedDict
from copy import copy
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import zipfile

SHEET = 'SUPP_PO_BULK_INVOICE_XLS'
HEADER = [
 'Requester Name or Email ID','Supplier Site','Bank Account Number','Invoice Type',
 'Invoice Number','Tax Applicable','Invoice Date (YYYYMMDD)','Service Start Date (YYYYMMDD)',
 'Service End Date (YYYYMMDD)','Digitally Signed Invoice(Y/N)','Bill To State','Ship To State',
 'Invoice Line Number','PO Number','PO Line Number','HSN SAC Code','Quantity',
 'Unit Price or Service Amount','Invoice Image Name','CGST (%)','CGST Amount',
 'SGST (%)','SGST Amount','IGST (%)','IGST Amount','TCS (%)','TCS Amount']
INVOICE_FIELDS = HEADER[:7]+[HEADER[9],HEADER[18]]
REQUIRED = INVOICE_FIELDS + ['Invoice Line Number','PO Number','PO Line Number','Quantity','Unit Price or Service Amount','CGST Amount','SGST Amount','Tax Amount (Rs)','Total Amount (Rs)']

def norm(v):
    return re.sub(r'\s+',' ',str(v or '').strip()).casefold()

def identifier(v):
    if v is None or isinstance(v,bool): raise ValueError('missing identifier')
    if isinstance(v,float) and v.is_integer(): return str(int(v))
    s=str(v).strip()
    if not s: raise ValueError('missing identifier')
    return s

def money(v):
    try: n=Decimal(str(v).replace(',','').strip())
    except (InvalidOperation, ValueError): raise ValueError(f'invalid numeric value {v!r}')
    if not n.is_finite(): raise ValueError('non-finite number')
    return n

def integer(v):
    n=money(v)
    if n<=0 or n!=n.to_integral_value(): raise ValueError(f'expected positive integer, found {v!r}')
    return int(n)

def invoice_date(v):
    if isinstance(v,(date,datetime)): return v.strftime('%Y%m%d')
    s=identifier(v)
    return datetime.strptime(s,'%Y%m%d').strftime('%Y%m%d')

def read_source(data):
    from openpyxl import load_workbook
    wb=load_workbook(BytesIO(data),read_only=True,data_only=True)
    try:
        candidates=[]
        for s in wb:
            first=next(s.iter_rows(values_only=True),())
            names=[norm(v) for v in first]
            if all(norm(k) in names for k in REQUIRED): candidates.append((s,names))
        if len(candidates)!=1: raise ValueError('Expected exactly one worksheet with the AXIS validated column headings.')
        sheet,names=candidates[0]
        if any(names.count(norm(k))!=1 for k in REQUIRED): raise ValueError('Duplicate required source columns.')
        positions={k:names.index(norm(k)) for k in REQUIRED}
        groups=OrderedDict()
        for idx, raw in enumerate(sheet.iter_rows(min_row=2,values_only=True),2):
            if not any(v is not None and str(v).strip() for v in raw):continue
            try:
                r={k:raw[i] if i<len(raw) else None for k,i in positions.items()}
                for k in INVOICE_FIELDS: r[k]=invoice_date(r[k]) if k=='Invoice Date (YYYYMMDD)' else identifier(r[k])
                if not re.fullmatch(r'[A-Za-z0-9_.-]+',r['Invoice Number']): raise ValueError('invalid invoice number')
                if not r['Invoice Image Name'].lower().endswith('.pdf'): raise ValueError('invoice image must be a PDF filename')
                for k in ['Invoice Line Number','PO Line Number']:r[k]=integer(r[k])
                r['PO Number']=identifier(r['PO Number'])
                for k in ['Quantity','Unit Price or Service Amount','CGST Amount','SGST Amount','Tax Amount (Rs)','Total Amount (Rs)']:r[k]=money(r[k])
                if r['Quantity']<=0:raise ValueError('quantity must be positive')
                if abs(r['CGST Amount']+r['SGST Amount']-r['Tax Amount (Rs)'])>Decimal('.01'):raise ValueError('tax amount does not reconcile')
                if abs(r['Quantity']*r['Unit Price or Service Amount']+r['Tax Amount (Rs)']-r['Total Amount (Rs)'])>Decimal('.01'):raise ValueError('total amount does not reconcile')
                groups.setdefault(r['Invoice Number'],[]).append(r)
            except ValueError as exc:raise ValueError(f'Excel row {idx}: {exc}') from exc
        if not groups:raise ValueError('No invoice lines found.')
        summary=[]
        for inv, rows in groups.items():
            for k in INVOICE_FIELDS:
                if len({r[k] for r in rows})!=1:raise ValueError(f'{inv}: inconsistent {k}')
            lines=[r['Invoice Line Number'] for r in rows]
            if len(set(lines))!=len(lines):raise ValueError(f'{inv}: duplicate invoice line numbers')
            rows.sort(key=lambda r:r['Invoice Line Number'])
            discrepancy=sum(any(abs(r['Quantity']*r['Unit Price or Service Amount']*Decimal('.09')-r[k])>Decimal('.02') for k in ('CGST Amount','SGST Amount')) for r in rows)
            summary.append({'Invoice Number':inv,'Lines':len(rows),'Source first line':min(lines),'Source last line':max(lines),'Non-sequential':sorted(lines)!=list(range(1,len(rows)+1)),'Tax rate review lines':discrepancy,'Service amount':float(sum(r['Quantity']*r['Unit Price or Service Amount'] for r in rows)),'CGST':float(sum(r['CGST Amount'] for r in rows)),'SGST':float(sum(r['SGST Amount'] for r in rows)),'Total amount':float(sum(r['Total Amount (Rs)'] for r in rows))})
        return groups, summary
    finally:wb.close()

def row_values(r, first, line_number):
    # Header values are blank on continuation lines, as specified by Read Me.
    out=[None]*27
    for k in INVOICE_FIELDS:
        if first:out[HEADER.index(k)]=r[k]
    out[12]=str(line_number)
    out[13]=r['PO Number']
    out[14]=r['PO Line Number']
    out[16]=format(r['Quantity'],'f')
    out[17]=float(r['Unit Price or Service Amount'])
    # Sample uses 9.0 in both rate columns; source amounts are preserved.
    out[19]='9.0' if r['Tax Applicable'].casefold()=='yes' else None
    out[20]=float(r['CGST Amount'])
    out[21]='9.0' if r['Tax Applicable'].casefold()=='yes' else None
    out[22]=float(r['SGST Amount'])
    return out

def convert(inputs,outdir,fmt,profile,timeout=240):
    exe=shutil.which('soffice') or shutil.which('libreoffice')
    if not exe:raise RuntimeError('LibreOffice is required for legacy .xls output. Install libreoffice-calc using packages.txt.')
    outdir.mkdir(parents=True,exist_ok=True)
    args=[exe,f'-env:UserInstallation={profile.as_uri()}','--headless','--convert-to',fmt,'--outdir',str(outdir),*[str(f) for f in inputs]]
    proc=subprocess.run(args,capture_output=True,text=True,timeout=timeout)
    ext=fmt.split(':')[0]
    expected=[outdir/(f.stem+'.'+ext) for f in inputs]
    if proc.returncode or not all(f.is_file() and f.stat().st_size>0 for f in expected):
        raise RuntimeError('Excel conversion failed: '+(proc.stderr or proc.stdout)[-1200:])
    return expected

def build_workbook(template,groups,output,renumber=False):
    from openpyxl import load_workbook
    wb=load_workbook(template)
    try:
        if SHEET not in wb.sheetnames:raise ValueError('Sample workbook does not have the required upload sheet.')
        s=wb[SHEET]
        if [norm(s.cell(1,c).value) for c in range(1,28)]!=[norm(h) for h in HEADER]:raise ValueError('Sample upload columns do not match the 27-column template.')
        # Retain instructions, hidden reference sheets, named ranges and header layout.
        styles=[[copy(s.cell(row,col)._style) for col in range(1,28)] for row in (2,3)]
        heights=[s.row_dimensions[i].height for i in (2,3)]
        if s.max_row>1:s.delete_rows(2,s.max_row-1)
        j=2
        for inv,rows in groups.items():
            for i,r in enumerate(rows):
                vals=row_values(r,i==0,i+1 if renumber else r['Invoice Line Number'])
                for c,val in enumerate(vals,1):
                    cell=s.cell(j,c); cell._style=copy(styles[0 if i==0 else 1][c-1]); cell.value=val
                    # Force literal identifiers and text, not Excel formulas.
                    if isinstance(val,str):cell.data_type='s'
                if heights[0 if i==0 else 1] is not None:s.row_dimensions[j].height=heights[0 if i==0 else 1]
                j+=1
        last=j-1
        if s.auto_filter.ref:s.auto_filter.ref=f'A1:AA{last}'
        # Extend existing dropdown rules (including disjoint CGST/SGST ranges).
        if s.data_validations:
            from openpyxl.utils import get_column_letter
            for dv in s.data_validations.dataValidation:
                cols=set()
                for rng in dv.ranges.ranges:
                    cols.update(range(rng.min_col,rng.max_col+1))
                dv.sqref=' '.join(f'{get_column_letter(c)}2:{get_column_letter(c)}{last}' for c in sorted(cols))
        wb.save(output)
    finally:wb.close()

def validate_output(file,groups,renumber):
    import xlrd
    wb=xlrd.open_workbook(str(file),on_demand=True)
    try:
        sheet=wb.sheet_by_name(SHEET)
        count=sum(len(rows) for rows in groups.values())
        if sheet.nrows!=count+1 or sheet.ncols!=27:
            raise ValueError('Generated XLS has an unexpected row or column count.')
        if [norm(v) for v in sheet.row_values(0)]!=[norm(v) for v in HEADER]:
            raise ValueError('Generated XLS header differs from the sample.')
        j=1
        for rows in groups.values():
            for i,r in enumerate(rows):
                want=row_values(r,i==0,i+1 if renumber else r['Invoice Line Number'])
                for c,(actual,expected) in enumerate(zip(sheet.row_values(j),want),1):
                    if expected is None:ok=actual==''
                    elif isinstance(expected,(int,float)):ok=isinstance(actual,(int,float)) and abs(actual-expected)<1e-7
                    else:ok=actual==expected
                    if not ok:raise ValueError(f'Generated XLS mismatch at row {j+1}, column {c}.')
                j+=1
    finally:wb.release_resources()

def generate(source,template,template_name,mode='combined',renumber=False):
    groups, summary=read_source(source)
    suffix=Path(template_name).suffix.lower()
    if suffix not in ('.xls','.xlsx'):raise ValueError('Upload a .xls or .xlsx sample template.')
    with tempfile.TemporaryDirectory(prefix='lc_axis_') as tmp:
        root=Path(tmp); profile=root/'profile'; sample=root/('sample'+suffix); sample.write_bytes(template)
        if suffix=='.xls':
            sample=convert([sample],root/'template_xlsx','xlsx',profile)[0]
        built=root/'built';built.mkdir()
        targets=[]
        if mode=='combined':
            p=built/'AXIS_PO_Invoice_Template.xlsx';build_workbook(sample,groups,p,renumber);targets.append(p)
        elif mode=='individual':
            for inv,rows in groups.items():
                p=built/(inv+'.xlsx');build_workbook(sample,{inv:rows},p,renumber);targets.append(p)
        else:raise ValueError('Invalid output mode')
        files=convert(targets,root/'output','xls:MS Excel 97',profile,timeout=max(240,60*len(targets)))
        if mode=='combined':
            validate_output(files[0],groups,renumber)
            return files[0].read_bytes(),files[0].name,summary
        for f,(inv,rows) in zip(files,groups.items()):validate_output(f,{inv:rows},renumber)
        buff=BytesIO()
        with zipfile.ZipFile(buff,'w',zipfile.ZIP_DEFLATED) as z:
            for f in files:z.write(f,f.name)
        return buff.getvalue(),'AXIS_Invoice_Templates.zip',summary
