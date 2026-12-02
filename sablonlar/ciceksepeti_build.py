import re,collections
TPY={'Turkuaz':'4194','Kırmızı':'4195','Mavi':'4196','Bordo':'4197','Turuncu':'4198','Yeşil':'4199','Sarı':'4200','Siyah':'4202','Kahverengi':'2005322','Mor':'2005323','Lacivert':'2005345','Beyaz':'2005667','Gümüş':'2005668','Altın':'2010422','Gri':'2010423','Çok Renkli':'2013058','Pembe':'4203','Şeffaf':'2214961'}
TRF={'Beyaz':'2120632','Mavi':'2120664','Siyah':'2120676','Bordo':'2040151','Gri':'2040161','Gümüş':'2040172','Kırmızı':'2040179','Lacivert':'2040186','Mor':'2040200','Pembe':'2040204','Sarı':'2040210','Turkuaz':'2040222','Turuncu':'2040223','Yeşil':'2040227','Altın':'2094329','Şeffaf':'2094331','Kahverengi':'2094355'}
TMAT={'Ağaç':'2055446','Akik':'2055447','Boynuz':'2183687','Doğal Taş':'2055455','Gümüş':'2055456','Gümüş Kaplama':'2089448','Sıkma Kehribar':'2055457','Ateş Kehribar':'2055457','Kehribar':'2055457','Kemik':'2094959','Kuka':'2055460','Oltu':'2055461','Metal':'2094943'}
KTR={'tesbih':'tesbih','kolye':'kolye','bileklik':'bileklik','kupe':'küpe','set':'takı seti'}
from openpyxl import load_workbook
S0=[('Solennel/Takıhan','/home/claude/work/Isilti_Silver_Kolye_Trendyol_Son.xlsx'),('Mia Vento','/home/claude/mia/out/Isilti_Silver_Kolye_MiaVento_Trendyol.xlsx'),('Gumush','/home/claude/gsh/out/Isilti_Silver_Kolye_Gumush_Trendyol.xlsx')]
BEDEN0={'Tek Ebat':'2013035','35':'2091045','36':'2089164','38':'2089165','40':'2174234','41':'2089166','42':'2174235','43':'2089167','45':'2194527','46':'2723451','50':'2010259','52':'2124625','54':'2124626','55':'2008741','56':'2124627','60':'2124631','62':'2010261','65':'2091047','70':'2413806','75':'2074389','80':'2091048'}
UZ={'35':'2055574','36':'2095079','40':'2070048','42':'2174233','43':'2771437','45':'2070049','50':'2070050','54':'2095067','55':'2070051','60':'2070052','65':'2070053','70':'2070054','75':'2070055','80':'2070056'}
RENK_PY={'Gümüş':'2005668','Altın':'2010422','Rose Gold':'2011197'}
RENK_F={'Gümüş':'2040172','Altın':'2094329','Rose Gold':'2094324'}
CINS={'Kadın / Kız':'2017061','Erkek':'2017062','Unisex':'2017063'}
YAS={'Yetişkin':'2095443','Çocuk':'2095441','Bebek':'2095440'}
TAS={'İnci':'2110988','Zirkon':'2110989','Opal':'2110981','Akik':'2110994','Zümrüt':'2110985','Safir':'2110983','Yakut':'2110984','Telkari':'2183678','Sedef':'2202528','Oniks':'2202532','Ametist':'2183635','Hematit':'2202525','Kehribar':'2110990','Turkuaz':'2202526','Firuze':'2202526','Kaplan Gözü':'2202524','Lapis Lazuli':'2202530','Ay Taşı':'2360458','Sitrin':'2417847','Zultanit':'2424153','Topaz':'2461300','Kristal':'2202529'}
def tr0(s): return s.replace('İ','i').replace('I','ı').lower()
DROP=re.compile(r'birebir|aynısı|swarovski|kapıda|havale|taksit|ödeme|kargo|garanti|fatura|iade|değişim|whatsapp|instagram|www|\.com|mağaza|şifa|tedavi|hastalı|enerji|negatif|stres|bağışıklık|kolesterol|sindirim|metabol|uğur getir|şans getir|korur\b|koruyucu',re.I)
def desc(d,name):
    d=str(d or '').replace('Işıltı Silver güvencesiyle ','').replace('Işıltı Silver güvencesiyle','')
    parts=re.split(r'(?<=[.!?])\s+',d); d=' '.join(p for p in parts if not DROP.search(p))
    d=re.sub(r'(?i)ışıltı silver|isilti silver','',d); d=re.sub(r'\s+',' ',d).strip()
    if len(d)<30: d=f'{name}. 925 ayar gümüşten üretilmiş {KTR[KIND]} modelidir. Günlük kullanımda ve özel günlerde şıklık katar. Kuru ve yumuşak bir bezle silmeniz parlaklığını korur.'
    return d
def tipi(n):
    t=tr0(n)
    if 'kolye ucu' in t or 'kolye uç' in t: return '2055553'
    if 'zincir' in t and not re.search(r'ucu|uçlu|figür|madalyon|harf|kalp|yıldız|taş',t): return '2055552'
    if 'gerdanlık' in t: return '2055554'
    return '2055551'
import sys
KIND=sys.argv[1] if len(sys.argv)>1 else 'kolye'
if KIND=='kolye': S=S0; BEDEN=BEDEN0; TPL='tpl.xlsx'; OUT='Ciceksepeti_Kolye.xlsx'
elif KIND=='tesbih':
    S=[('Solennel/Takıhan','/home/claude/work/Isilti_Silver_Tesbih_Trendyol.xlsx'),('Gumush','/home/claude/gsh/out/Isilti_Silver_Tesbih_Gumush_Trendyol.xlsx')]
    BEDEN={'Tek Ebat':None}; TPL='tpl_ts.xlsx'; OUT='Ciceksepeti_Tesbih.xlsx'
elif KIND=='set':
    S=[('Mia Vento','/home/claude/mia/out/Isilti_Silver_Set_MiaVento_Trendyol.xlsx'),('Gumush','/home/claude/gsh/out/Isilti_Silver_Set_Gumush_Trendyol.xlsx')]
    BEDEN={'Tek Ebat':None}; TPL='tpl_st.xlsx'; OUT='Ciceksepeti_Set.xlsx'
elif KIND=='kupe':
    S=[('Solennel/Takıhan','/home/claude/work/Isilti_Silver_Kupe_Trendyol_Son.xlsx'),('Mia Vento','/home/claude/mia/out/Isilti_Silver_Kupe_MiaVento_Trendyol.xlsx'),('Gumush','/home/claude/gsh/out/Isilti_Silver_Kupe_Gumush_Trendyol.xlsx')]
    BEDEN={'Tek Ebat':None}; TPL='tpl_kp.xlsx'; OUT='Ciceksepeti_Kupe.xlsx'
else:
    S=[('Solennel/Takıhan','/home/claude/work/Isilti_Silver_Bileklik_Trendyol_Son.xlsx'),('Mia Vento','/home/claude/mia/out/Isilti_Silver_Bileklik_MiaVento_Trendyol.xlsx'),('Osmanlı Gümüş','/home/claude/osm/Isilti_Silver_Bileklik_OsmanliGumus_Trendyol.xlsx'),('Gumush','/home/claude/gsh/out/Isilti_Silver_Bileklik_Gumush_Trendyol.xlsx')]
    BEDEN={'Tek Ebat':'2013035','10':'2008161','11':'2008164','12':'2008214','26':'2007965','15':'2008781','16':'2008462','17':'2008187','18':'2008238','19':'2007958','20':'2007959','21':'2007960','22':'2007961','23':'2007962','24':'2007963','25':'2007964'}; TPL='tpl_bl.xlsx'; OUT='Ciceksepeti_Bileklik.xlsx'
wb=load_workbook(TPL); ws=wb['Ürünlerim']; H={c.value:c.column for c in ws[1]}
i=2; stats=collections.Counter(); seenb=set(); miss=collections.Counter()
for src,f in S:
    w=load_workbook(f,read_only=True).worksheets[0]; it=w.iter_rows(values_only=True); h=list(next(it))
    for r in it:
        if not r[0]: continue
        d=dict(zip(h,r))
        if d['Barkod'] in seenb: miss['tekrar barkod']+=1; continue
        seenb.add(d['Barkod'])
        name=re.sub(r'(?i)ışıltı silver|isilti silver','',str(d['Ürün Adı'])).strip()
        b=str(d.get('Beden') or 'Tek Ebat'); bcode=BEDEN.get(b)
        if not bcode and KIND not in('kupe','set','tesbih'): miss['beden kodu yok '+b]+=1; continue
        renk=d.get('Renk') or 'Gümüş'
        feats=[CINS.get(d.get('Cinsiyet'),'2017061'),'2055535',RENK_F.get(renk,'2040172'),YAS.get(d.get('Yaş Grubu'),'2095443')] if KIND not in('tesbih',) else []
        if KIND=='kolye':
            feats+=['2055475','2055456',tipi(name)]
            if b in UZ: feats.append(UZ[b])
            t=d.get('Taş Cinsi')
            if t in TAS: feats.append(TAS[t])
        elif KIND=='bileklik': feats.append('2055485')
        elif KIND=='tesbih':
            feats=['2017060','2095443']
            rk=d.get('Renk')
            if rk in TRF: feats.append(TRF[rk])
            mt=d.get('Materyal')
            if mt in TMAT: feats.append(TMAT[mt])
            t=tr0(name); tc=None
            for kk,v in (('oltu','2110991'),('kehribar','2110990'),('akik','2110994'),('oniks','2202532'),('hematit','2202525'),('kaplan','2202524'),('lapis','2202530'),('firuze','2202526'),('turkuaz','2202526'),('ametist','2183635'),('kuka','2360461'),('kemik','2183681'),('boynuz','2183679'),('sedef','2202528'),('ağaç','2110992'),('ahşap','2110992'),('jasper','2360459'),('amazonit','2202531'),('havlit','2202527'),('kuvars','2202529'),('necef','2417846'),('gümüş','2110987')):
                if kk in t: tc=v; break
            if tc: feats.append(tc)
        else: feats=[]
        if KIND=='set': renk_ok=True
        imgs=[d.get(f'Görsel {k}') for k in range(1,9) if d.get(f'Görsel {k}')][:5]
        sale=d["Trendyol'da Satılacak Fiyat (KDV Dahil)"]; old=d['Piyasa Satış Fiyatı (KDV Dahil)']
        row={'Model Kodu':d['Model Kodu'],'Tedarikçi Ürün Stok Kodu':d['Model Kodu'],'Ürün Adı':name,'Tedarikçi Varyant Stok Kodu':d['Barkod'],'Barkod':d['Barkod'],
             'Varyant Yapan Özellikler':bcode,'Ürün Yapan Özellik':(TPY.get(renk,'2013058') if KIND=='tesbih' else RENK_PY.get(renk,'2005668')),'Ürün Özellikleri':','.join(feats),'Stok Miktarı':d['Ürün Stok Adedi'],
             'KDV Dahil Satış Fiyatı':sale,'KDV Dahil Üstü Çizili Fiyat':old if old and old>sale else None,'Sipariş Gönderim Türü':2,'Kargoya Veriliş Süresi':5,'Açıklama':desc(d['Ürün Açıklaması'],name)}
        for k,u in enumerate(imgs,1): row[f'Ürün Görseli {k}']=u
        for k,v in row.items():
            if v is not None: ws.cell(i,H[k]).value=v
        for k in ('Varyant Yapan Özellikler','Ürün Yapan Özellik','Ürün Özellikleri'): ws.cell(i,H[k]).number_format='@'
        i+=1; stats[src]+=1
wb.save(OUT); print(dict(stats),i-2,dict(miss))
