import json,re,io,os,sys,time,urllib.parse,urllib.request,concurrent.futures as cf,collections
from PIL import Image
from openpyxl import load_workbook
BASE='https://raw.githubusercontent.com/iremsatr/isilti-silver-gorseller/main/'
U='/mnt/user-data/uploads/'
def tr0(s): return s.replace('İ','i').replace('I','ı').lower()
keep=json.load(open('keep.json'))
CFG={ # template, code, prefix, barcode start, model start
 'kolye':('3797bb37-gumus-kolye_8','1247','sltslvrkly',1159,885),
 'bileklik':('f6605dbc-gumus-bileklik_4','1239','sltslvrblklk',724,552),
 'kupe':('9ebe6200-gumus-kupe_1','1255','sltslvrkp',832,690),
 'yuzuk':('fda14616-gumus-yuzuk_2','1259','sltslvryzk',14632,1386),
 'set':('d7d71c62-gumus-set','1265','sltslvrst',66,66),
 'tesbih':('69ccfe4b-tesbih','1823','sltslvrtsb',266,266),
 'alyans':('761f5cbd-gumus-alyans','5598','sltslvralyns',6051,277),
}
def kind(a):
    c0,c1=a['cat'][0],(a['cat'][1] if len(a['cat'])>1 else '')
    if c0=='Yüzük': return 'alyans' if c1=='Alyanslar' else 'yuzuk'
    if c0 in('Kolye','Zincir'): return 'kolye'
    if c0=='Tesbih': return None if c1 in('Tesbih Malzemeleri','Kazaziye Püskül') else 'tesbih'
    return {'Bileklik':'bileklik','Küpe':'kupe','Set':'set'}.get(c0)
DROP=re.compile(r'gumush|garanti|fatura|kargo|kampanya|indirim|sertifika|ödeme|kapıda|havale|eft\b|taksit|sipariş|iade|değişim|mağaza|iletişim|whatsapp|instagram|birebir|aynı görünüm|swarovski|www|\.com|%\s*\d|ücretsiz|stok|müşteri|şifa|tedavi|enerji|negatif|pozitif|burç|burc|korur|korun|koruyucu|uğur getir|şans getir|şans taşı|stres|sağlık|bağışıklık|ruhsal|çakra|alerji|kutsal|tılsım|hediye kutusu|kutusunda|sapma olabil',re.I)
RULES=[(r'(?i)gümüş kaplama','gümüş, kaplama'),(r'(?i)\brolex\s*',''),(r'(?i)\bmermi\s+','')]
def cname(n):
    n=n.replace('​','').replace('\xa0',' '); n=re.sub(r'(?i)gumush','',n); n=re.sub(r'(?i)swarovski','Kristal',n)
    return re.sub(r'\s+',' ',n).strip(' -|')[:100]
def color(n):
    t=tr0(n)
    if 'rose' in t: return 'Rose Gold'
    if re.search(r'\bgold\b|altın kaplama|sarı',t): return 'Altın'
    return 'Gümüş'
PL={'Gümüş':'','Altın':'Gold kaplamalıdır. ','Rose Gold':'Rose kaplamalıdır. '}
def cdesc(a,name,c,k):
    d=a['desc'] or ''
    d=re.split(r'ÜRÜNÜN TÜM ÖZELLİKLERİ|Favorilerime Ekle|Ürün Değerlendirmeleri|\{\s*"@context"',d)[0]
    d=re.sub(r'(\d)\.\s+(\d)',r'\1.\2',d); parts=re.split(r'(?<=[.!?])\s+|(?<=[.!?])(?=[A-ZÇĞİÖŞÜ])',d); kp=[p.strip() for p in parts if p.strip() and not DROP.search(p)]
    d=' '.join(kp)
    for p,t in RULES: d=re.sub(p,t,d)
    d=re.sub(r'\s+',' ',d).strip()
    if len(d)<90:
        what={'tesbih':'tesbih modelidir','alyans':'alyans modelidir'}.get(k,'takı modelidir')
        mat='' if k=='tesbih' else '925 ayar gümüşten üretilmiş '
        d=f'{name}. {mat}{what}. {PL[c] if k!="tesbih" else ""}Işıltı Silver güvencesiyle özenle hazırlanır; günlük kullanımda ve özel günlerde şıklık katar. Parfüm ve kimyasallarla temasından kaçınmanız, kuru ve yumuşak bir bezle silmeniz ürünün parlaklığını korur.'
    return d[:4000]
def stone(n,allowed):
    t=tr0(n); cands=[]
    for kk,v in (('inci','İnci'),('ametist','Ametist'),('safir','Safir'),('yakut','Yakut'),('zümrüt','Zümrüt'),('opal','Opal'),('oniks','Oniks'),('akik','Akik'),('sitrin','Sitrin'),('firuze','Firuze'),('turkuaz','Turkuaz'),('ay taşı','Ay Taşı'),('hematit','Hematit'),('sedef','Sedef'),('zultanit','Zultanit'),('kehribar','Kehribar'),('lapis','Lapis Lazuli'),('kaplan gözü','Kaplan Gözü'),('mercan','Kırmızı Mercan'),('labradorit','Labradorit'),('malakit','Malakit'),('telkari','Telkari')):
        if kk in t: cands.append(v)
    if 'firuze' in t: cands+=['Turkuaz','Doğal Taş']
    if re.search(r'oniks|akik|doğal ?taş|kaplan|lapis|mercan|malakit|kehribar',t): cands.append('Doğal Taş')
    if re.search(r'zirkon|montür|baget|taşlı|tektaş|tek taş|pırlanta|kristal|elmas|ice cut|su yolu',t): cands+=['Zirkon','Kristal']
    for c in cands:
        if c in allowed: return c
    return 'Taş Yok' if 'Taş Yok' in allowed else None
ANIM=re.compile(r'\bsedef|\binci(li|ler|si|yle|den|nin)?\b|\bmercan|deve kemi|\bkemik|boynuz|fildiş|\bderi(li|den)?\b|istiridye|deniz kabu',re.I)
def lists(tpl):
    ws=load_workbook(U+tpl+'.xlsx')['Urun_Ozellik_Bilgileri']; L={}
    for col in ws.iter_cols(values_only=True):
        v=[str(x) for x in col if x is not None]
        if v: L[v[0]]=set(v[1:])
    return L
def dl(j):
    u,fp=j
    if os.path.exists(fp): return fp,True
    for t in range(5):
        try:
            b=urllib.request.urlopen(urllib.request.Request(urllib.parse.quote(u,safe=':/%'),headers={'User-Agent':'Mozilla/5.0'}),timeout=60).read()
            im=Image.open(io.BytesIO(b))
            if im.mode in('RGBA','LA','P'):
                im=im.convert('RGBA'); bg=Image.new('RGB',im.size,'white'); bg.paste(im,mask=im.split()[3]); im=bg
            else: im=im.convert('RGB')
            im.thumbnail((800,800)); im.save(fp,'JPEG',quality=82); return fp,True
        except Exception: time.sleep(1.5)
    return fp,False
def num(s):
    if not s: return None
    m=re.search(r'([\d,]+\.\d+|[\d,]+)',s); return float(m.group(1).replace(',','')) if m else None
def run(key):
    tpl,code,PFX,b0,m0=CFG[key]; L=lists(tpl)
    items=[]; skip=collections.Counter()
    for a in keep:
        if kind(a)!=key: continue
        n=tr0(a['name'])
        if a['kisi'] or re.search(r'kişiye|isimli|isim yaz|isme|sevgiliye mektup',n): skip['kişiye özel']+=1; continue
        if re.search(r'çelik|bakır|bijuteri',n): skip['gümüş değil']+=1; continue
        items.append(a)
    imgdir=f'img/{key}'; os.makedirs(imgdir,exist_ok=True); jobs=[]; mod={}
    for i,a in enumerate(items): mod[a['url']]=f'{PFX}{m0+i}'
    for a in items:
        for k,u in enumerate(a['w'][:8],1): jobs.append((u,f"{imgdir}/{mod[a['url']]}_{k}.jpg"))
    with cf.ThreadPoolExecutor(12) as ex: res=dict(ex.map(dl,jobs))
    bad={f for f,ok in res.items() if not ok}; print(key,'items',len(items),'images',len(jobs),'bad',len(bad),dict(skip),flush=True)
    wb=load_workbook(U+tpl+'.xlsx'); ws=wb.worksheets[0]; hd={c.value:c.column for c in ws[1]}
    for rr in range(2,ws.max_row+1):
        for c in ws[rr]: c.value=None
    i=2; bc=b0; nrows=0; miss=collections.Counter()
    PERS=re.compile(r'kişiye özel|isim(ler)?(ini|inizi)? (de )?(kazı|yazdır|yazıla|işlen)|isminizi|ismini (yaz|kazı)|yazdırabilirsiniz',re.I)
    for a in items:
        if PERS.search(a['desc'][:2500]) or ('plaka' in tr0(a['name']) and 'çocuk' in tr0(a['name'])): miss['isim yazılabilen (elendi)']+=1; open('skipped.txt','a').write(mod[a['url']]+'\n'); continue
        if ANIM.search(a['name']+' '+cdesc(a,cname(a['name']),color(a['name']),key)): miss['hayvansal menşeli (elendi)']+=1; open('skipped.txt','a').write(mod[a['url']]+'\n'); continue
        m=mod[a['url']]; name=cname(a['name']); n=tr0(a['name']); c=color(a['name'])
        files=[f"{m}_{k}.jpg" for k in range(1,len(a['w'][:8])+1) if f"{imgdir}/{m}_{k}.jpg" not in bad]
        if not files: miss['görsel yok']+=1; continue
        sale=round(a['ld_price']*1.3); old=num(a['old_txt']); lst=max(round((old or 0)*1.3),sale)
        stk=max(1,min(int(a['stok'] or 1),10))
        c1=a['cat'][1] if len(a['cat'])>1 else ''
        if re.search(r'kadın erkek|erkek kadın|unisex',n): gender='Unisex'
        elif 'Erkek' in c1 or 'erkek' in n: gender='Erkek'
        elif 'Çocuk' in c1: gender='Erkek' if re.search(r'erkek çocuk',n) else ('Kadın / Kız' if re.search(r'kız',n) else 'Unisex')
        else: gender='Kadın / Kız'
        age='Bebek' if 'bebek' in n else ('Çocuk' if ('Çocuk' in c1 or 'çocuk' in n) else 'Yetişkin')
        base={'Marka':'Işıltı Silver','Kategori':code,'Para Birimi':'TRY','Ürün Adı':name,'Ürün Açıklaması':cdesc(a,name,c,key),'Piyasa Satış Fiyatı (KDV Dahil)':lst,"Trendyol'da Satılacak Fiyat (KDV Dahil)":sale,'KDV Oranı':20,'Desi':1,'Sevkiyat Süresi':3,'Menşei':'TR'}
        if key=='tesbih':
            mat=next((v for kk,v in (('sıkma kehribar','Sıkma Kehribar'),('kuka','Kuka'),('oltu','Oltu'),('deve kemi','Kemik'),('kazaziye','Gümüş'),('gümüş','Gümüş'),('kehribar','Sıkma Kehribar')) if kk in n),'Doğal Taş')
            tas='Kehribar' if 'kehribar' in n else ('Oltu Taşı' if 'oltu' in n else ('Yok' if mat in('Gümüş','Kuka','Kemik') else 'Doğal Taş'))
            rk=next((v for kk,v in (('bordo','Bordo'),('kırmızı','Kırmızı'),('turuncu','Turuncu'),('sarı','Sarı'),('bal','Sarı'),('yeşil','Yeşil'),('mavi','Mavi'),('lacivert','Lacivert'),('mor','Mor'),('siyah','Siyah'),('beyaz','Beyaz'),('gri','Gri'),('kahve','Kahverengi'),('pembe','Pembe'),('şeffaf','Şeffaf'),('füme','Gri')) if kk in n),None)
            if not rk: rk={'Sıkma Kehribar':'Sarı','Kuka':'Kahverengi','Oltu':'Siyah','Kemik':'Beyaz','Gümüş':'Gümüş'}.get(mat,'Çok Renkli')
            base.update({'Renk':rk,'Web Color':rk if rk in L['Web Color'] else 'Çok Renkli','Materyal':mat,'Taş Cinsi':tas,'Kullanım Talimatı/Uyarıları':'Kuru ve yumuşak bir bezle silin.'})
        elif key!='alyans':
            mat='Gümüş' if c=='Gümüş' else 'Gümüş Kaplama'
            if mat not in L['Materyal']: mat='Gümüş'
            base.update({'Renk':c,'Web Color':{'Gümüş':'Gümüş','Altın':'Altın','Rose Gold':'Pembe'}[c],'Materyal':mat,'Ayar':'925 Ayar','Cinsiyet':gender,'Yaş Grubu':age,'Taş Cinsi':stone(a['name']+' '+a['desc'][:300],L.get('Taş Cinsi',set()))})
            if 'Bakım Talimatları (Genel)' in L: base['Bakım Talimatları (Genel)']='Kuru ve yumuşak bir bezle silin.' if 'Kuru ve yumuşak bir bezle silin.' in L['Bakım Talimatları (Genel)'] else 'Ürünün kullanım ömrünü korumak için ürüne özel bakım talimatlarını takip ediniz.'
        for k,f in enumerate(files,1): base[f'Görsel {k}']=BASE+f
        opt={o['name']:[v for v,ok in o['vals'] if ok] for o in a['opts']}
        if key in('yuzuk','alyans'):
            sz=opt.get('Yüzük Ölçüsü') or []
            variants=[(s,max(1,min(stk//max(1,len(sz)) or 1,10))) for s in sz] if sz else [('Tek Ebat',stk)]
        elif key in('kolye','bileklik'):
            ln=[re.sub(r'\D','',v) for v in opt.get('Uzunluk',[])]
            if not ln:
                mm=re.search(r'(\d{2})\s*cm',n) or re.search(r'(?i)(?:uzunlu\w*|boy)\s*:?\s*(\d{2})\s*cm',a['desc'] or '')
                ln=[mm.group(1)] if mm else ['Tek Ebat' if 'Tek Ebat' in L['Beden'] else ('45' if key=='kolye' else 'Tek Ebat')]
            variants=[(b,stk) for b in ln]
        elif key=='set':
            mm=re.search(r'(?i)(?:uzunlu\w*|boy)\s*:?\s*(\d{2})\s*cm',a['desc'] or ''); ln=int(mm.group(1)) if mm else 45
            if 'Boyut/Ebat' in L: base['Boyut/Ebat']='45 cm' if ln>=45 else '40 cm'
            dd=tr0(a['desc'][:1500]); cnt=sum(w in dd for w in ('kolye','küpe','bileklik','yüzük'))
            pi={2:"2'li",3:"3'lü",4:"4'lü"}.get(cnt)
            base['Paket İçeriği']=pi if pi in L.get('Paket İçeriği',set()) else 'Belirtilmemiş'
            variants=[(None,stk)]
        else: variants=[(None,stk)]
        seenb=set()
        for b,s in variants:
            if b in seenb: continue
            seenb.add(b)
            row=dict(base); row['Barkod']=f'{PFX}{bc}'; row['Stok Kodu']=row['Barkod']; row['Model Kodu']=m; row['Ürün Stok Adedi']=s
            if b is not None:
                if 'Beden' in L and b not in L['Beden']: miss['beden dışı '+str(b)]+=1; continue
                row['Beden']=b
            bc+=1
            for h,v in row.items():
                if v is not None and h in hd: ws.cell(i,hd[h]).value=v
            ws.cell(i,hd['Kategori']).number_format='@'; ws.cell(i,hd['Kategori']).value=code
            i+=1; nrows+=1
    out=f'out/Isilti_Silver_{key.capitalize()}_Gumush_Trendyol.xlsx'; wb.save(out)
    print(key,'rows',nrows,'barcode',b0,'-',bc-1,'models',m0,'-',m0+len(items)-1,dict(miss),flush=True)
for k in sys.argv[1:]: run(k)
