import re
from decimal import Decimal, ROUND_CEILING
import fitz
from balances import invoice_key

NUM=r'[-−+]?\d[\d,]*\.\d{2}'

def parse_amount(value):
    return Decimal(value.replace(',', '').replace('−', '-'))

def words(n):
    small='zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen'.split()
    tens='zero ten twenty thirty forty fifty sixty seventy eighty ninety'.split()
    if n<20:return small[n]
    if n<100:return tens[n//10]+(' '+small[n%10] if n%10 else '')
    for base,label in [(10000000,'crore'),(100000,'lakh'),(1000,'thousand'),(100,'hundred')]:
        if n>=base:return words(n//base)+' '+label+(' '+words(n%base) if n%base else '')

def process(data, round_up=False, opening_balances=None):
    with fitz.open(stream=data,filetype='pdf') as doc:
        p=doc[0]; w,h=p.rect.width,p.rect.height
        if p.rotation or abs(w/h-595.276/841.89)>.015:raise ValueError('Unsupported page geometry')
        def region(x0,y0,x1,y1):return fitz.Rect(x0*w/595.276,y0*h/841.89,x1*w/595.276,y1*h/841.89)
        spans=[s for b in p.get_text('dict')['blocks'] for l in b.get('lines',[]) for s in l['spans']]
        def pick(rect,pattern):
            matches=[(s,m) for s in spans if rect.contains(fitz.Point((s['bbox'][0]+s['bbox'][2])/2,(s['bbox'][1]+s['bbox'][3])/2)) for m in re.finditer(pattern,s['text'])]
            if len(matches)!=1:raise ValueError('Missing or ambiguous field: '+str(rect))
            return matches[0]
        text=p.get_text()
        if not all(k in text for k in ['Total Current Charges','Previous Balance','Last Payment','Account Balance','PAYMENT SLIP','Amount in Words']):raise ValueError('Unsupported invoice layout')
        # Locate amounts in known layout zones, allowing both supplied variants.
        fields=[('top',(440,120,590,155)),('previous',(15,240,100,270)),('last',(105,240,200,270)),('balance',(395,240,495,270)),('payable',(495,235,590,255)),('slip',(10,725,390,750)),('counterfoil',(465,765,590,790))]
        s,m=pick(region(330,414,420,433),NUM); amount=parse_amount(m.group())
        inv_match = re.search(r'Invoice No:\s*([^\s]+)', text)
        if not inv_match:
            raise ValueError('Invoice number missing')
        inv_key = invoice_key(inv_match.group(1))
        if opening_balances is not None and inv_key not in opening_balances:
            raise ValueError(f'Invoice {inv_key} not found in opening-balance Excel.')
        opening = opening_balances[inv_key] if opening_balances is not None else Decimal('0.00')
        balance = opening + amount
        # A net credit is not a payment due. Keep the signed account balance.
        due = max(Decimal('0.00'), balance)
        payable = due.quantize(Decimal('1'), rounding=ROUND_CEILING) if round_up else due
        expected = {}
        jobs=[]; old={}
        def replace(s,original,new):
            hits=p.search_for(original,clip=fitz.Rect(s['bbox'])+(-.5,-.5,.5,.5))
            if len(hits)!=1:raise ValueError('Cannot uniquely locate '+original)
            r=hits[0]; jobs.append((r,new,s['size'],s['origin'][1],bool(s['flags']&16)))
        for key,coords in fields:
            s,m=pick(region(*coords),NUM); old[key]=m.group()
            value = opening if key == 'previous' else Decimal('0') if key == 'last' else balance if key == 'balance' else payable
            expected[key] = value
            replace(s,m.group(),f'{value:.2f}')
        # Amount in words is a two-line field in the supplied template.
        line1,_=pick(region(260,55,590,73),r'Rupees.*')
        candidates=[s for s in spans if region(250,72,590,83).contains(fitz.Point((s['bbox'][0]+s['bbox'][2])/2,(s['bbox'][1]+s['bbox'][3])/2)) and 'only' in s['text'].lower()]
        if len(candidates)!=1:raise ValueError('Unsupported amount-in-words layout')
        whole=int(payable); paise=int((payable-whole)*100)
        phrase='Rupees '+words(whole)+(' and '+words(paise)+' paise' if paise else '')+' only'
        # Put entire wording across two available lines without changing the label.
        font='hebo'; size=8; first=''; second=''
        for word in phrase.split():
            trial=(first+' '+word).strip()
            if not second and fitz.get_text_length(trial,fontname=font,fontsize=size)<w-line1['bbox'][0]-15:first=trial
            else:second=(second+' '+word).strip()
        if fitz.get_text_length(second,fontname=font,fontsize=size)>w-candidates[0]['bbox'][0]-15:raise ValueError('Amount words too long')
        for s,new in [(line1,first),(candidates[0],second)]:
            r=fitz.Rect(s['bbox']); r.y0=s['origin'][1]-7; r.y1=s['origin'][1]+1
            jobs.append((r,new,size,s['origin'][1],True))
        # Remove obsolete rounding labels, without changing other content.
        for r in p.search_for('(Rounded Up)'):jobs.append((r,'',7,r.y1-2,False))
        for r,_,_,_,_ in jobs:p.add_redact_annot(r,fill=(1,1,1))
        p.apply_redactions(images=0,graphics=0)
        if 'Amount in Words' not in p.get_text():
            label=next(s for s in spans if s['text'].strip()=='Amount in Words:')
            p.insert_text(label['origin'],'Amount in Words:',fontsize=label['size'],fontname='helv')
        for r,new,size,y,bold in jobs:
            font='hebo' if bold else 'helv'
            if new:p.insert_text((r.x0,y),new,fontsize=size,fontname=font)
        # Make the changed page unmistakably a non-payable review draft.
        # Preserve the original e-invoice QR; disable only the payment QR.
        box=region(423,538,565,662)
        p.draw_rect(box,color=None,fill=(1,1,1),overlay=True)
        # Keep review identification readable. Original-value text stays in the app reconciliation.
        notice = 'REVIEW COPY - CUSTOM OPENING BALANCE - NOT FOR PAYMENT' if opening_balances is not None else 'CURRENT CHARGES ONLY - REVIEW COPY - NOT FOR PAYMENT'
        if balance < 0:
            notice = 'REVIEW COPY - CREDIT BALANCE - NO PAYMENT DUE'
        if p.insert_textbox(region(15,805,580,821), notice, fontsize=9,fontname='hebo',color=(.25,.25,.25),align=1) < 0:
            raise ValueError('Review notice does not fit')
        out=doc.tobytes(garbage=4,deflate=True)
        with fitz.open(stream=out,filetype='pdf') as check:
            page = check[0]
            if len(check)!=len(doc) or notice not in page.get_text():
                raise ValueError('Output validation failed')
            for key, coords in fields:
                found = [parse_amount(v) for v in re.findall(NUM,page.get_text(clip=region(*coords)))]
                if found != [expected[key]]:
                    raise ValueError(f'Output validation failed for {key}: {found}')
            found = [parse_amount(v) for v in re.findall(NUM,page.get_text(clip=region(330,414,420,433)))]
            if found != [amount]:
                raise ValueError('Current charges changed unexpectedly')
        def identifier(label):
            m=re.search(label+r'\s*([^\s]+)',text);return m.group(1) if m else ''
        return out,{'Account':identifier('Account No:'),'Invoice':identifier('Invoice No:'),'Original payable':old['top'],'Previous balance':old['previous'],'Last payment':old['last'],'Current charges':float(amount),'Applied opening balance':float(opening),'Proposed account balance':float(balance),'Proposed payable':float(payable),'Status':'Review draft'}
