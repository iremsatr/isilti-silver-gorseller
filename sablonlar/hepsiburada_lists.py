import json,re
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string,get_column_letter
def lists(f):
    wb=load_workbook(f); ws=wb.worksheets[1]; hl=wb['Hidden-LoopUp']
    cols={get_column_letter(i+1):[x for x in c[1:] if x is not None] for i,c in enumerate(hl.iter_cols(values_only=True))}
    hdr={get_column_letter(c.column):c.value for c in ws[3]}
    out={}
    for d in ws.data_validations.dataValidation:
        if d.formula1 and 'Hidden' in str(d.formula1):
            col=str(d.sqref).split(':')[0].rstrip('0123456789')
            src=re.search(r"\$([A-Z]+)\$",str(d.formula1)).group(1)
            out[hdr[col]]=[str(x).strip() for x in cols[src]]
    return out
if __name__=='__main__':
    A={k:lists(k+'.xlsx') for k in ('kolye','bileklik','kupe','yuzuk','set','tesbih','piercing')}
    json.dump(A,open('lists.json','w'),ensure_ascii=False)
    for k,L in A.items(): print(k,{h:len(v) for h,v in L.items()})
