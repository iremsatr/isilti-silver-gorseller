import json,re,sys,collections
from openpyxl import load_workbook
A=json.load(open('lists.json'))
def rows(f):
    ws=load_workbook(f,read_only=True).worksheets[0]; it=ws.iter_rows(values_only=True); h=list(next(it)); return [dict(zip(h,r)) for r in it if r[0]]
def nz(x): x=str(x).strip(); return re.sub(r'\.0$','',x).lower()
def pick(kind,col,cands):
    L=A[kind].get(col)
    if L is None: return None
    idx={nz(v):v for v in L}
    for c in cands:
        if c is None: continue
        v=idx.get(nz(c))
        if v is not None:
            try: return int(float(v)) if re.fullmatch(r'\d+(\.0)?',v) else v
            except: return v
    return None
def tr0(s): return s.replace('İ','i').replace('I','ı').lower()
DROP=re.compile(r'birebir|aynısı|swarovski|kapıda|havale|taksit|ödeme|kargo|garanti|fatura|iade|değişim|whatsapp|instagram|www|\.com|mağaza|şifa|tedavi|hastalı|enerji|negatif|stres|bağışıklık|kolesterol|sindirim|metabol|uğur getir|şans getir|korur\b|koruyucu|ruh|erdem|duygusal|mutluluk|kararlılık|güven|kampanya|indirim|fiyat',re.I)
def desc(d,name,kind):
    d=str(d or '').replace('Işıltı Silver güvencesiyle ','').replace('Işıltı Silver güvencesiyle','')
    d=' '.join(p for p in re.split(r'(?<=[.!?])\s+',d) if not DROP.search(p))
    d=re.sub(r'(?i)ışıltı silver|isilti silver','',d); d=re.sub(r'\s+',' ',d).strip()
    if len(d)<40: d=f'{name}. 925 ayar gümüşten üretilmiştir. Günlük kullanımda ve özel günlerde şıklık katar. Kuru ve yumuşak bir bezle silmeniz parlaklığını korur.' if kind!='tesbih' else f'{name}. El işçiliğiyle hazırlanmış tesbih modelidir. Kuru ve yumuşak bir bezle silmeniz ürünün güzelliğini korur.'
    return d
RENK={'Gümüş':['Gümüş','Silver'],'Altın':['Altın','Gold'],'Rose Gold':['Rose Gold','Rose','Pembe']}
TAS={'Taş Yok':['Taş Yok','Taşsız','Yok'],None:['Taş Yok','Taşsız','Yok'],'Zirkon':['Zirkon','Zirkon Taş'],'Pırlanta':['Zirkon','Zirkon Taş'],'Turkuaz':['Turkuaz','Firuze','Firuze - Turkuaz'],'Firuze':['Firuze','Turkuaz'],'Lapis Lazuli':['Lapis Lazuli','Lapis'],'Doğal Taş':['Doğal Taş','Doğal Taşlar'],'İnci':['İnci','Mayorka İnci'],'Kehribar':['Kehribar','Sıkma Kehribar'],'Oltu Taşı':['Oltu','Oltu Taşı'],'Kristal':['Kristal','Kristal Taş']}
def tas(t): return TAS.get(t,[t])
def gender(g,kind):
    g={'Kadın / Kız':'Kadın'}.get(g,g) or 'Kadın'
    return [g,'Unisex','Kadın'] if g=='Unisex' else [g]
SRC={
 'kolye':['/home/claude/work/Isilti_Silver_Kolye_Trendyol_Son.xlsx','/home/claude/mia/out/Isilti_Silver_Kolye_MiaVento_Trendyol.xlsx','/home/claude/gsh/out/Isilti_Silver_Kolye_Gumush_Trendyol.xlsx'],
 'bileklik':['/home/claude/work/Isilti_Silver_Bileklik_Trendyol_Son.xlsx','/home/claude/mia/out/Isilti_Silver_Bileklik_MiaVento_Trendyol.xlsx','/home/claude/osm/Isilti_Silver_Bileklik_OsmanliGumus_Trendyol.xlsx','/home/claude/gsh/out/Isilti_Silver_Bileklik_Gumush_Trendyol.xlsx'],
 'kupe':['/home/claude/work/Isilti_Silver_Kupe_Trendyol_Son.xlsx','/home/claude/mia/out/Isilti_Silver_Kupe_MiaVento_Trendyol.xlsx','/home/claude/gsh/out/Isilti_Silver_Kupe_Gumush_Trendyol.xlsx'],
 'yuzuk':['/home/claude/work/Isilti_Silver_Yuzuk_Trendyol_Son.xlsx','/home/claude/work/Isilti_Silver_Yuzuk_Indigo_Trendyol.xlsx','/home/claude/mia/out/Isilti_Silver_Yuzuk_MiaVento_Trendyol.xlsx','/home/claude/gsh/out/Isilti_Silver_Yuzuk_Gumush_Trendyol.xlsx'],
 'set':['/home/claude/mia/out/Isilti_Silver_Set_MiaVento_Trendyol.xlsx','/home/claude/gsh/out/Isilti_Silver_Set_Gumush_Trendyol.xlsx'],
 'tesbih':['/home/claude/work/Isilti_Silver_Tesbih_Trendyol.xlsx','/home/claude/gsh/out/Isilti_Silver_Tesbih_Gumush_Trendyol.xlsx'],
}
SRC['piercing']=SRC['kupe']
PIER=re.compile(r'tragus|kıkırdak|piercing|helix|septum|hızma|burun|göbek',re.I)
OUT={'kolye':'Hepsiburada_Kolye','bileklik':'Hepsiburada_Bileklik','kupe':'Hepsiburada_Kupe','yuzuk':'Hepsiburada_Yuzuk','set':'Hepsiburada_Taki_Seti','tesbih':'Hepsiburada_Tesbih','piercing':'Hepsiburada_Piercing'}
def tesbih_sizes(t):
    tane=None; uz=None
    m=re.search(r'(?:tane\s*(?:ebatı|ebadı|boyu?|ölçüsü|çapı)?)\s*:?\s*(\d+[.,]?\d*)\s*[x*×]\s*(\d+[.,]?\d*)\s*mm',t,re.I) or re.search(r'(\d+[.,]?\d*)\s*[x*×]\s*(\d+[.,]?\d*)\s*mm',t,re.I)
    if m: tane=[f"{m.group(1).replace('.',',')} x {m.group(2).replace('.',',')} mm"]
    else:
        m=re.search(r'tane\s*(?:ebatı|ebadı|boyu?|ölçüsü|çapı)?\s*:?\s*(\d+[.,]?\d*)\s*(mm|cm)',t,re.I) or re.search(r'(\d+[.,]?\d*)\s*mm',t,re.I)
        if m:
            v=float(m.group(1).replace(',','.'))*(10 if m.group(2 if m.re.groups>1 else 0)=='cm' else 1) if m.re.groups>1 else float(m.group(1).replace(',','.'))
            s=('%g'%v).replace('.',',')
            if v>=3: tane=[f'{s} mm']
    for m in re.finditer(r'(toplam\s*)?uzunlu\w*\s*:?\s*(\d+[.,]?\d*)\s*(cm|mm)?',t,re.I):
        v=float(m.group(2).replace(',','.'))
        if v<15: continue
        uz=v
        if m.group(1): break
    return tane,uz
def near(kind,col,v,unit):
    if v is None: return None
    best=None
    for x in A[kind][col]:
        m=re.fullmatch(r'(\d+(?:,\d+)?)\s*'+unit,x.strip())
        if m:
            d=abs(float(m.group(1).replace(',','.'))-v)
            if best is None or d<best[0]: best=(d,x)
    return best[1] if best and best[0]<=max(1.0,v*0.06) else None
def run(kind):
    wb=load_workbook(f'{kind}.xlsx'); ws=wb.worksheets[1]
    hdr=[c.value for c in ws[3]]
    col={}
    for i,h in enumerate(hdr,1): col.setdefault(h,i)
    i=4; n=0; miss=collections.Counter(); seen=set(); models=set()
    for f in SRC[kind]:
        for d in rows(f):
            name=str(d['Ürün Adı']).strip()
            isp=bool(PIER.search(name))
            if kind=='kupe' and isp: continue
            if kind=='piercing' and not isp: continue
            if d['Barkod'] in seen: continue
            seen.add(d['Barkod'])
            renk=d.get('Renk') or 'Gümüş'
            row={'Ürün Adı':('Işıltı Silver '+re.sub(r'(?i)^ışıltı silver\s*','',name))[:255],'Satıcı Stok Kodu':d['Barkod'],'Barkod':d['Barkod'],'Model Kodu':d['Model Kodu'],
                 'Ürün Açıklaması':desc(d['Ürün Açıklaması'],name,kind),'Marka':'Işıltı Silver','Desi':1,'KDV':20,'Garanti Süresi (Ay)':0,
                 'Fiyat':d["Trendyol'da Satılacak Fiyat (KDV Dahil)"],'Stok':d['Ürün Stok Adedi'],'Menşei':pick(kind,'Menşei',['TR - (Türkiye)','TR (Türkiye)'])}
            imgs=[d.get(f'Görsel {k}') for k in range(1,11) if d.get(f'Görsel {k}')]
            for k,u in enumerate(imgs[:10],1): row[f'Görsel{k}']=u
            b=str(d.get('Beden') or 'Tek Ebat'); g=d.get('Cinsiyet'); t=d.get('Taş Cinsi')
            if kind!='tesbih':
                row['Renk']=pick(kind,'Renk',RENK.get(renk,['Gümüş']))
                row['Maden']=pick(kind,'Maden',['925 Ayar Gümüş','Gümüş'])
                row['Maden Rengi']=pick(kind,'Maden Rengi',RENK.get(renk,['Gümüş']))
                row['Kullanıcı Cinsiyeti']=pick(kind,'Kullanıcı Cinsiyeti',gender(g,kind))
                row['Taş Cinsi']=pick(kind,'Taş Cinsi',tas(t))
                row['Yüzey - Taş Tipi']=pick(kind,'Yüzey - Taş Tipi',tas(t))
                row['Materyal']=pick(kind,'Materyal',['925 Ayar Gümüş','Gümüş']) if kind!='set' else '925 Ayar Gümüş'
            if kind=='kolye':
                row['Ayar']=pick(kind,'Ayar',['925 Ayar Gümüş','925'])
                row['Türü']=pick(kind,'Türü',['Taşsız'] if t in(None,'Taş Yok') else (['Doğal Taş'] if t=='Doğal Taş' else []))
                if b!='Tek Ebat':
                    row['Zincir Uzunluğu']=pick(kind,'Zincir Uzunluğu',[f'{b} cm']); row['Ölçü Seçenekleri']=pick(kind,'Ölçü Seçenekleri',[f'{b} cm'])
            elif kind=='bileklik':
                row['Ayar']=pick(kind,'Ayar',['925']); row['Setli / Tekil']='Tekil Ürün'
                row['Türü']=pick(kind,'Türü',['Taşsız'] if t in(None,'Taş Yok') else (['Doğal Taş'] if t=='Doğal Taş' else ['Taşlı']))
                if b!='Tek Ebat': row['Ölçü Seçenekleri']=pick(kind,'Ölçü Seçenekleri',[f'{b} cm',b])
            elif kind=='kupe':
                row['Ayar']=pick(kind,'Ayar',['925 Ayar','925'])
            elif kind=='piercing':
                row['Kullanıcı Cinsiyeti']=pick(kind,'Kullanıcı Cinsiyeti',gender(g,kind))
            elif kind=='yuzuk':
                row['Cinsiyet']=pick(kind,'Cinsiyet',gender(g,kind)+['Kadın'])
                if b!='Tek Ebat':
                    v=pick(kind,'Yüzük Ölçüsü',[b])
                    if v is None: miss['ölçü listede yok '+b]+=1
                    row['Yüzük Ölçüsü']=v
            elif kind=='set':
                row['Taş Türü']=pick(kind,'Taş Türü',tas(t)); row['Setli / Tekil']='Setli Ürün'
                row['Kaplama']=pick(kind,'Kaplama',{'Gümüş':['Rodyum Kaplama','925 Ayar Gümüş'],'Altın':['Altın Kaplama','Gold Kaplama'],'Rose Gold':['Rose Altın']}.get(renk,['925 Ayar Gümüş']))
                pi=str(d.get('Paket İçeriği') or ''); m=re.match(r'(\d)',pi)
                if m: row['Parça Sayısı']=pick(kind,'Parça Sayısı',[f'{m.group(1)} Parça'])
                row['Kullanım Alanı']=pick(kind,'Kullanım Alanı',['Günlük Kullanım'])
            elif kind=='tesbih':
                nm=tr0(name); mat=d.get('Materyal'); 
                row['Renk']=pick(kind,'Renk',[renk,'Çok Renkli'])
                MC={'Oltu':['Oltu Taşı','Oltu'],'Doğal Taş':['Doğal Taş'],'Gümüş':['925 Ayar Gümüş','Gümüş'],'Gümüş Kaplama':['Gümüş Kaplama'],'Sıkma Kehribar':['Natural Sıkma Kehribar','Kehribar'],'Ateş Kehribar':['Ateş Kehribar'],'Kuka':['Kuka'],'Boynuz':['Koç Boynuzu','Bufalo Boynuzu'],'Kemik':['Kemik']}
                cand=[]
                for kk,v in (('akik','Akik'),('oniks','Oniks'),('kaplan','Kaplan Gözü Doğaltaş'),('firuze','Firuze Turkuaz Doğaltaş'),('havlit','Havlit Doğaltaş'),('necef','Necef Taşı'),('opal','Opal Doğaltaş'),('ay taşı','Ay Taşı'),('kuka','Kuka'),('oltu','Oltu Taşı'),('kehribar','Kehribar'),('gümüş','925 Ayar Gümüş')):
                    if kk in nm: cand.append(v)
                row['Malzeme']=pick(kind,'Malzeme',cand+MC.get(mat,[])+['Doğal Taş'])
                tc=[]
                for kk,v in (('akik','Akik'),('oniks','Oniks'),('kaplan','Kaplan Gözü'),('hematit','Hematit'),('firuze','Firuze'),('turkuaz','Turkuaz'),('lapis','Lapis'),('ametist','Ametist'),('necef','Necef'),('opal','Opal'),('ay taşı','Ay Taşı'),('jasper','Jasper'),('kuvars','Kuvars'),('kuka','Kuka'),('kemik','Kemik'),('boynuz','Boynuz'),('sedef','Sedef'),('mercan','Mercan'),('ateş kehribar','Ateş Kehribar'),('sıkma kehribar','Sıkma Kehribar'),('kehribar','Kehribar'),('oltu','Oltu Taşı'),('kristal','Kristal'),('zirkon','Zirkon')):
                    if kk in nm: tc.append(v)
                tc+= {'Oltu Taşı':['Oltu Taşı'],'Kehribar':['Kehribar'],'Doğal Taş':['Doğal Taş'],'Ağaç':['Ahşap'],'Yok':['Taşsız']}.get(t,[])
                row['Taş Türü']=pick(kind,'Taş Türü',tc+['Taşsız'])
                tn,uz=tesbih_sizes(name+' '+str(d['Ürün Açıklaması']))
                row['Tane Ölçüsü']=pick(kind,'Tane Ölçüsü',tn or [])
                if not row['Tane Ölçüsü'] and tn and ' x ' not in tn[0]: row['Tane Ölçüsü']=near(kind,'Tane Ölçüsü',float(tn[0].split()[0].replace(',','.')),'mm')
                if not row['Tane Ölçüsü'] and tn and ' x ' in tn[0]: row['Tane Ölçüsü']=tn[0]
                row['Uzunluk']=pick(kind,'Uzunluk',[('%g'%uz).replace('.',',')+' cm']) if uz else None
                if not row['Uzunluk'] and uz: row['Uzunluk']=near(kind,'Uzunluk',uz,'cm')
                if not row['Tane Ölçüsü']: miss['tane ölçüsü yok']+=1
                if not row['Uzunluk']: miss['uzunluk yok']+=1
                row['Setli / Tekil']='Tekil Ürün'; row['Kutu/Çanta Dahil']='Hayır'
            for k,v in row.items():
                if v not in (None,'') and k in col: ws.cell(i,col[k]).value=v
            i+=1; n+=1; models.add(d['Model Kodu'])
    wb.save(OUT[kind]+'.xlsx'); print(kind,n,'satır',len(models),'ürün',dict(miss))
for k in sys.argv[1:]: run(k)
