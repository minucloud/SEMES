"""Explicit manufacturer table transcription, not family-wide inference.
Catalogue additions are candidates; their presence is not observed company usage.
"""
VERSION = '2026-12-23.compat-v3'
TE = 'TE Connectivity'
SOURCES = {
 'V3_TE_D1000': (TE, 'Dynamic D-1000 catalogue', 'https://www.te.com/commerce/DocumentDelivery/DDEController?Action=srchrtrv&DocFormat=pdf&DocLang=English&DocNm=dynamic-d-1000-series&DocType=Catalog+Section&PartCntxt=1-1827864-8', 'pp.5,8,12: contact tables, D1100 exclusions, D1200D X-key', 'official catalogue; revision not confirmed'),
 'V3_TE_HD3': (TE, 'HMN-HD3-10-M customer drawing 2312733', 'https://www.te.com/commerce/DocumentDelivery/DDEController?Action=srchrtrv&DocFormat=pdf&DocLang=English&DocNm=2312733&DocType=Customer+Drawing&PartCntxt=2312733-2', 'sheet1 tables1-2', 'A2 / 2019-04-22'),
 'V3_TE_HMN': (TE, 'HMN modular catalogue; manufacturer-authored distributor mirror', 'https://www.hcytech.com.tw/uploadfiles/95/Catalog/2016-TE/07-hmn-modular-series.pdf', 'printed pp.213,221,223', '2016; exact old identifiers only'),
 'V3_TE_HD_ALL': (TE, 'HDC Dynamic catalogue; manufacturer-authored distributor mirror', 'https://www.gec-tokyo.co.jp/files/components/te-connectivity/heavy-duty-dynamic-connectors/te-conectivity_hdc-dynamic-datasheet.pdf#page=7', 'pp.3-7 frames and HD1/3/4/5 contact tables', 'manufacturer catalogue; exact variants'),
 'V3_H_Q': ('HARTING', 'Han Q catalogue; manufacturer-authored distributor mirror', 'https://www-ftckamf0hvg4htft.a02.azurefd.net/wordpressprd/wp-content/uploads/2021/05/13INDCON_HAN-Q.pdf#page=25', 'Han13.24-26 and 13.39-40', '2021 mirror'),
 'V3_H_Q12': ('HARTING', 'Han Q12 and Han D selection table', 'https://b2b.harting.com/files/livebooks/ja/PRD0200000100089/downloads/32.pdf', 'Han13.32', 'official catalogue'),
 'V3_H_MOD': ('HARTING', 'Han Modular; manufacturer-authored distributor mirror', 'https://www-ftckamf0hvg4htft.a02.azurefd.net/wordpressprd/wp-content/uploads/2021/05/13INDCON_HAN-MODULAR.pdf#page=44', 'Han06.43-44 CD power/signal cavities', '2021 mirror'),
 'V3_J_SM': ('JST', 'SM connector catalogue', 'https://www.jst-mfg.com/product/pdf/eng/eSM.pdf', 'PDF pp.3-4', 'official catalogue'),
 'V3_J_XL': ('JST', 'XL wire-to-wire catalogue', 'https://www.jst-mfg.com/product/pdf/eng/eXL2.pdf', 'PDF pp.2-3', 'official catalogue'),
 'V3_M_MINI': ('MOLEX', 'Mini-Fit Jr application specification', 'https://www.molex.com/content/dam/molex/molex-dot-com/products/automated/en-us/applicationspecificationspdf/555/5556/55560002-AS-000.pdf', 'pp.2-3 family table and plating exclusion', 'A1 / 2025-01-09'),
 'V3_M_MICRO': ('MOLEX', 'Micro-Fit application specification', 'https://www.molex.com/content/dam/molex/molex-dot-com/products/automated/en-us/applicationspecificationspdf/430/43045/430450001-AS-000.pdf', 'pp.1-2; 43031-5xxx for TPA only', 'official application specification'),
 'V3_M_PICO': ('MOLEX', 'PicoBlade application specification', 'https://www.molex.com/content/dam/molex/molex-dot-com/products/automated/en-us/applicationspecificationspdf/510/51021/510210000-AS-000.pdf', 'p.1 application table', 'A / 2018-11-02'),
 'V3_M_LOCK': ('MOLEX', 'Micro-Lock Plus 1.25 single-row product specification', 'https://www.molex.com/content/dam/molex/molex-dot-com/products/automated/en-us/productspecificationpdf/505/505565/5055651000-PS-000.pdf', 'p.1 interface table', 'B / 2021-06-25'),
 'V3_M_MEGA': ('MOLEX', 'Mega-Fit TPA generation compatibility', 'https://www.molex.com/content/dam/molex/molex-dot-com/en_us/pdf/product-briefs/987652-1861.pdf', 'p.2 explicit old/new tables', '2020-01'),
 'V3_D_HOOD': ('DDK', '17JE hood kits', 'https://www.connector.fujikura.com/English/products/rectangular/17JEHOOD/17JE_hood_ENG.pdf', 'pp.2-5 applicability and screw codes', '2025-03-21'),
 'V3_3M': ('3M', 'Mini-Clamp sensor connector selection', 'https://multimedia.3m.com/mws/media/1385762O/ens-166.pdf', 'p.4 ordering table', 'ENS-166-E(1018)'),
 'V3_XP_CH': ('XP Power', 'CH RF power-supply OEM mating kit', 'https://www.xppower.com/storage/portals/0/pdfs/SF_CH.pdf#page=1', 'p.1 input power mating-kit BOM', '2020-03-20; OEM kit, not company-use evidence'),
 'V3_OMEGA': ('OMEGA', 'SMPW miniature thermocouple connectors', 'https://www.dwyeromega.com/ja-jp/miniature-thermocouple-connectors/p/SMPW-SMP-HMP-HMPW', 'K calibration and male/female selector', 'official product catalogue'),
}


def catalog():
    parts, rules = {}, []
    def part(maker, pn, kind, family, source, location='', aliases=(), **facts):
        row = parts.setdefault((maker, pn), dict(manufacturer=maker, part_number=pn, category=kind, family=family, source=source, location=location, aliases=[], facts={}))
        row['facts'].update(facts)
        row['aliases'] = list(dict.fromkeys([*row['aliases'], *aliases]))
    def rule(rid, maker, left, right, source, location, scope='CONTACT_FIT', decision='OK', conditions='', required=None):
        rules.append(dict(id=rid, manufacturer=maker, left=list(left), right=list(right), source=source, location=location, scope=scope, decision=decision, conditions=conditions or 'Catalogue-defined mechanical interface only. Wire/crimp, electrical loading and workmanship are separate checks.', required=required or {}))

    # Dynamic 1000: discrete AWG sets, packaging variants and plating variants.
    rec, tabs, small, large = [], [], [], []
    ranges = [('S','28,30',.6,1.2,1827569,1827586,1903111,1903115,None),
              ('M','22,24,26,28',1.08,1.6,1827570,1827587,1903112,1903116,(1871303,1871743,1903120,1903124)),
              ('L','22,24,26,28',1.08,1.9,1827571,1827588,1903113,1903117,(1871304,1871744,1903121,1903125)),
              ('2L','18,20,22',1.4,2.2,1827572,1827589,1903114,1903118,(1871731,1871745,1903122,1903126))]
    for size,awgs,od0,od1,rs,rl,ts,tl,tins in ranges:
        for gender,bases,target in [('SOCKET',(rs,rl),rec),('PIN',(ts,tl),tabs)]:
            for form,base in zip(('STRIP','LOOSE'),bases):
                for suffix,thick in [('2',.38),('4',.20)]:
                    pn=f'{base}-{suffix}'
                    part(TE,pn,'CONTACT','Dynamic 1000 '+size,'V3_TE_D1000','p.5',contact_gender=gender,wire_awg_set=awgs,insulation_min_mm=od0,insulation_max_mm=od1,plating='GOLD',plating_thickness_um=thick,contact_size=size,packaging_form=form,termination='CRIMP')
                    target.append(pn)
                    if gender=='SOCKET': (small if size in ('S','M') else large).append(pn)
        if tins:
            for gender,bases,target in [('SOCKET',tins[:2],rec),('PIN',tins[2:],tabs)]:
                for form,base in zip(('STRIP','LOOSE'),bases):
                    pn=f'{base}-1'
                    part(TE,pn,'CONTACT','Dynamic 1000 '+size,'V3_TE_D1000','p.5',contact_gender=gender,wire_awg_set=awgs,insulation_min_mm=od0,insulation_max_mm=od1,plating='TIN',contact_size=size,packaging_form=form,termination='CRIMP')
                    target.append(pn)
                    if gender=='SOCKET': (small if size in ('S','M') else large).append(pn)
    d1100=['1-1827863-1','1-1827863-4']
    for pn in d1100:
        part(TE,pn,'CONNECTOR','Dynamic D1100D','V3_TE_D1000','p.8',housing_style='RECEPTACLE',contact_gender='SOCKET',pitch_mm=2.0,keying='X',termination='CRIMP')
    rule('TE_D1100_CONTACT',TE,d1100,small,'V3_TE_D1000','p.5 notes1-2; p.8')
    rule('TE_D1100_L_REJECT',TE,d1100,large,'V3_TE_D1000','p.5 note1',decision='NG',conditions='D1100 housings cannot accept L or 2L contacts.')
    rule('TE_D1100_TAB_REJECT',TE,d1100,tabs,'V3_TE_D1000','p.5 note2',decision='NG',conditions='Tab contacts cannot be installed in a receptacle housing.')
    d1200=['1-1827864-3','1-1827864-6','1-1827864-8']
    for pn,poles in zip(d1200,(6,12,16)):
        part(TE,pn,'CONNECTOR','Dynamic D1200D','V3_TE_D1000','p.12 X-key table',positions=poles,rows=2,pitch_mm=2.5,keying='X',housing_style='RECEPTACLE',contact_gender='SOCKET',termination='CRIMP',temp_min_C=-55,temp_max_C=105)
        suffix=pn.split('-')[-1]
        for base,orientation in [('1827876','RIGHT_ANGLE'),('1827875','VERTICAL')]:
            mate=f'1-{base}-{suffix}'
            part(TE,mate,'CONNECTOR','Dynamic D1200D','V3_TE_D1000','p.12 X-key gold .38 header',positions=poles,rows=2,pitch_mm=2.5,keying='X',contact_gender='PIN',plating='GOLD',housing_style='PCB_HEADER',mounting_orientation=orientation)
            rule('TE_D1200_MATE_'+base+'_'+suffix,TE,[pn],[mate],'V3_TE_D1000','p.12 same-row header',scope='MATING_INTERFACE')
    rule('TE_D1200_CONTACT',TE,d1200,rec,'V3_TE_D1000','pp.5,12 contact selection')
    rule('TE_D1200_TAB_REJECT',TE,d1200,tabs,'V3_TE_D1000','p.5 note2',decision='NG')
    # No free-hanging 16-position tab housing is listed: do not invent one.
    for suffix,poles in [('3',6),('6',12)]:
        hs=[f'1-1903130-{suffix}',f'1-1903131-{suffix}']
        for pn in hs: part(TE,pn,'CONNECTOR','Dynamic D1200D','V3_TE_D1000','p.12',positions=poles,rows=2,pitch_mm=2.5,keying='X',contact_gender='PIN',housing_style='TAB',termination='CRIMP')
        rule('TE_D1200_TAB_CONTACT_'+suffix,TE,hs,tabs,'V3_TE_D1000','pp.5,12')
        rule('TE_D1200_CABLE_MATE_'+suffix,TE,[f'1-1827864-{suffix}'],hs,'V3_TE_D1000','p.12',scope='MATING_INTERFACE')

    # HMN conventional modules; exact legacy mnemonic/order-code mappings.
    cm,cf,dm,df=[],[],[],[]
    for nominal,awg,code in [(1.5,'16','015'),(2.5,'14','025'),(4.,'12','040'),(6.,'10','060')]:
        for gender,prefix,num,target in [('PIN','CMM','1',cm),('SOCKET','CMF','2',cf)]:
            pn=f'{prefix}-{nominal:.1f}'
            part(TE,pn,'CONTACT','HMN 40A','V3_TE_HMN','printed p.213',aliases=[f'T204000{num}{code}-000'],contact_gender=gender,wire_awg_set=awg,wire_nominal_mm2=nominal,plating='SILVER',strip_length_mm=8.,termination='CRIMP')
            target.append(pn)
    for nominal,awg,code,strip in [(.14,'22,24,26','002',8),(.5,'20','005',8),(.75,'18','008',8),(1.,'18','010',8),(1.5,'16','015',8),(2.5,'14','025',6)]:
        for plating,prefix,stem in [('SILVER','C','T202000'),('GOLD','D','T202001')]:
            for gender,end,num,target in [('PIN','DM','1',dm),('SOCKET','DF','2',df)]:
                pn=f'{prefix}{end}-{nominal:g}' if nominal!=1. else f'{prefix}{end}-1.0'
                bounds={'wire_min_mm2':.14,'wire_max_mm2':.37} if nominal==.14 else {'wire_nominal_mm2':nominal}
                part(TE,pn,'CONTACT','HMN 10A','V3_TE_HMN','printed pp.221,223',aliases=[f'{stem}{num}{code}-000'],contact_gender=gender,wire_awg_set=awg,plating=plating,strip_length_mm=strip,termination='CRIMP',**bounds)
                target.append(pn)
    for size,poles,mc,fc in [('004',4,cm,cf),('012',12,dm,df),('017',17,dm,df)]:
        for gender,suffix,num,contacts in [('PIN','M','1',mc),('SOCKET','F','2',fc)]:
            pn='HMN-'+size+'-'+suffix
            part(TE,pn,'INSERT','HMN-'+size,'V3_TE_HMN','printed pp.213,221,223',aliases=[f'T2111{size[-2:]}2{num}01-000'],positions=poles,contact_gender=gender,termination='CRIMP')
            rule('TE_HMN_'+size+'_'+suffix,TE,[pn],contacts,'V3_TE_HMN','printed '+{'004':'213','012':'221','017':'223'}[size])
        rule('TE_HMN_MATE_'+size,TE,['HMN-'+size+'-M'],['HMN-'+size+'-F'],'V3_TE_HMN','same-page male/female module',scope='MATING_INTERFACE',conditions='Module interface only; fixing frames and full module layout are separate checks.')

    hd_groups={}
    hdm,hdf=[],[]
    for suffix,size,awgs,lo,hi,od0,od1 in [(1,'S','28,30',.05,.1,.6,1.2),(2,'M','22,24,26,28',.08,.37,1.08,1.6),(3,'L','22,24,26,28',.08,.37,1.08,1.9),(4,'2L','18,20,22',.34,.87,1.4,2.2)]:
        for gender,bases,target in [('PIN',('2316663','2316669'),hdm),('SOCKET',('2316670','2316671'),hdf)]:
            for base,form in zip(bases,('STRIP','LOOSE')):
                pn=f'{base}-{suffix}'
                part(TE,pn,'CONTACT','HDC HD1','V3_TE_HD_ALL','p.4',contact_gender=gender,contact_size=size,wire_awg_set=awgs,wire_min_mm2=lo,wire_max_mm2=hi,insulation_min_mm=od0,insulation_max_mm=od1,plating='GOLD',plating_thickness_um=.38,packaging_form=form,termination='CRIMP')
                target.append(pn)
    for name,num,poles,gender,contacts in [('HMN-HD1-24-M','2316315-2',24,'PIN',hdm),('HMN-HD1-24-F','2316316-2',24,'SOCKET',hdf),('HMN-HD1-48-M','2312729-2',48,'PIN',hdm),('HMN-HD1-48-F','2312730-2',48,'SOCKET',hdf)]:
        part(TE,name,'INSERT','HDC HD1','V3_TE_HD_ALL','p.4',aliases=[num],positions=poles,contact_gender=gender,termination='CRIMP')
        rule('TE_'+num,TE,[name],contacts if poles==24 else contacts[:4],'V3_TE_HD_ALL','p.4')
        if poles==48: rule('TE_'+num+'_REJECT',TE,[name],contacts[4:],'V3_TE_HD_ALL','p.4 exclusion',decision='NG',conditions='L/2L contacts cannot fit HD1-48.')
        hd_groups[name]=gender
    hd3m,hd3f=[],[]
    for suffix,size,awgs,lo,hi,od0,od1 in [(1,'S','24,26,28',.08,.2,.8,1.4),(2,'M','20,22,24',.2,.5,1.2,2.6),(3,'L','16,18,20',.5,1.25,1.8,2.8),(4,'2L','14,16',1.25,2.2,2.2,2.8),(5,'3L','14,16',1.25,2.2,3.1,3.8)]:
        for base in ('2316815','2316817'):
            pn=f'{base}-{suffix}'
            part(TE,pn,'CONTACT','HDC HD3','V3_TE_HD3','Table1',contact_gender='PIN',wire_awg_set=awgs,wire_min_mm2=lo,wire_max_mm2=hi,insulation_min_mm=od0,insulation_max_mm=od1,contact_size=size,termination='CRIMP')
            hd3m.append(pn)
        for base in ('2298107','2311162'):
            pn=f'{base}-{suffix}'
            part(TE,pn,'CONTACT','HDC HD3','V3_TE_HD_ALL','p.5',contact_gender='SOCKET',wire_awg_set=awgs,insulation_min_mm=od0,insulation_max_mm=3.4 if suffix==5 else od1,plating='GOLD',termination='CRIMP')
            hd3f.append(pn)
    for name,num,gender,contacts,sid in [('HMN-HD3-10-M','2312733-2','PIN',hd3m,'V3_TE_HD3'),('HMN-HD3-10-F','2312734-2','SOCKET',hd3f,'V3_TE_HD_ALL')]:
        part(TE,name,'INSERT','HDC HD3',sid,'p.5 / exact male drawing',aliases=[num],positions=10,contact_gender=gender,termination='CRIMP')
        rule('TE_'+num,TE,[name],contacts,sid,'Table1 / catalogue p.5');hd_groups[name]=gender
    hd4m,hd4f,hd5m,hd5f=[],[],[],[]
    table4=[('22,20',.30,.5,1.58,2.56,'1-2287732-2','1-2288019-1','2287721-2','2288020-1',.76),('20,18,16',.5,1.42,1.8,3.23,'1-2040016-2','1-2040586-1','2040015-2','2040587-1',.38),('16,14',1.25,2.2,2,3.75,'1-1747419-2','1-1747501-2','1747418-2','1747499-2',.38),('14,12',2.2,3.5,2.9,4.1,'1-1747416-2','1-1747500-2','1747415-2','1747498-2',.38)]
    table5=[('16,14',1.25,2.,3.,3.8,'84696-1','2013594-1','179955-2','316040-2',.2),('12,10',3.5,5.5,4.,5.2,'84695-1','2013593-1','179956-2','316041-2',.2),('8',8.,8.,4.9,7.8,'2316819-1','2316820-1','1318696-2','1318697-2',.2)]
    for family,table,pm,pf,page in [('HDC HD4',table4,hd4m,hd4f,'p.6'),('HDC HD5',table5,hd5m,hd5f,'p.7')]:
        for awgs,lo,hi,od0,od1,ms,ml,fs,fl,gold in table:
            for gender,pns,target in [('PIN',(ms,ml),pm),('SOCKET',(fs,fl),pf)]:
                for pn in pns:
                    part(TE,pn,'CONTACT',family,'V3_TE_HD_ALL',page,contact_gender=gender,wire_awg_set=awgs,wire_min_mm2=lo,wire_max_mm2=hi,insulation_min_mm=od0,insulation_max_mm=od1,plating='GOLD',plating_thickness_um=gold,termination='CRIMP');target.append(pn)
    for stem,poles,mnum,fnum,mc,fc in [('HMN-HD4-6',6,'2312735-2','2312736-2',hd4m,hd4f),('HMN-HD5-3',3,'2312737-2','2312738-2',hd5m,hd5f)]:
        for suffix,num,gender,contacts in [('M',mnum,'PIN',mc),('F',fnum,'SOCKET',fc)]:
            name=stem+'-'+suffix
            part(TE,name,'INSERT',stem,'V3_TE_HD_ALL','pp.6-7',aliases=[num],positions=poles,contact_gender=gender,termination='CRIMP')
            rule('TE_'+num,TE,[name],contacts,'V3_TE_HD_ALL','pp.6-7');hd_groups[name]=gender
    for stem in ('HMN-HD1-24','HMN-HD1-48','HMN-HD3-10','HMN-HD4-6','HMN-HD5-3'):
        rule('TE_MATE_'+stem,TE,[stem+'-M'],[stem+'-F'],'V3_TE_HD_ALL','pp.4-7',scope='MATING_INTERFACE',required={'module_layout_matches':True},conditions='Module pair interface; actual frame and module-slot layout must match.')
    for shell,n,stem in [('H6B',2,'006'),('H10B',3,'010'),('H16B',4,'016'),('H24B',6,'024')]:
        for suffix,digit,gender in [('M','1','PIN'),('F','2','SOCKET')]:
            pn=f'T207{stem}4{digit}01-002';alias=f'{shell}N-T{n}-{suffix}-HD'
            part(TE,pn,'FRAME','HMN HD frame','V3_TE_HD_ALL','p.3',aliases=[alias],shell_size=shell,module_capacity=n,contact_gender=gender)
            rule('TE_FRAME_'+pn,TE,[name for name,g in hd_groups.items() if g==gender],[pn],'V3_TE_HD_ALL','p.3 HD frames',scope='MODULE_FRAME',conditions='One-module mounting interface only. Full slot capacity and layout are separate checks.')
    part(TE,'T2079104101-002','FRAME','HMN HD frame','V3_TE_HD3','Table2',shell_size='H10A',module_capacity=1,contact_gender='PIN')
    rule('TE_HD3_H10A_FRAME',TE,['HMN-HD3-10-M'],['T2079104101-002'],'V3_TE_HD3','Table2',scope='MODULE_FRAME')

    # Han Q coded5, Q12, Q High Density each have a different precise roster.
    em=['09330006127','09330006121','09330006114','09330006105','09330006104','09330006102']
    ef=['09330006227','09330006220','09330006214','09330006205','09330006204','09330006202']
    dm=['09150006104','09150006103','09150006105','09150006102','09150006101','09150006106']
    df=['09150006204','09150006203','09150006205','09150006202','09150006201','09150006206']
    for family,sid,male,female in [('Han E','V3_H_Q',em,ef),('Han D','V3_H_Q12',dm,df)]:
        for gender,pns in [('PIN',male),('SOCKET',female)]:
            for pn,mm2 in zip(pns,[None,.5,.75,1.,1.5,2.5]):
                bounds={'wire_min_mm2':.14,'wire_max_mm2':.37} if mm2 is None else {'wire_nominal_mm2':mm2}
                part('HARTING',pn,'CONTACT',family,sid,'Han13.25 / Han13.32',contact_gender=gender,plating='SILVER',termination='CRIMP',**bounds)
    for pn,gender,contacts in [('09120053004','PIN',em),('09120053104','SOCKET',ef)]:
        part('HARTING',pn,'INSERT','Han Q 5/0 coded','V3_H_Q','Han13.25',positions=5,contact_gender=gender,termination='CRIMP',shell_size='3 A')
        rule('H_Q5_'+gender,'HARTING',[pn],contacts,'V3_H_Q','Han13.25')
    rule('H_Q5_CODED_MATE','HARTING',['09120053004'],['09120053104'],'V3_H_Q','Han13.24-25',scope='MATING_INTERFACE',required={'coding_matches':True},conditions='Coding arrangement must match; equal pole count alone is insufficient.')
    for pn,gender,contacts in [('09120123001','PIN',dm),('09120123101','SOCKET',df)]:
        part('HARTING',pn,'INSERT','Han Q 12/0','V3_H_Q12','Han13.32',positions=12,contact_gender=gender,shell_size='3 A',termination='CRIMP; PE QUICK-LOCK')
        rule('H_Q12_'+gender,'HARTING',[pn],contacts,'V3_H_Q12','Han13.32')
    rule('H_Q12_MATE','HARTING',['09120123001'],['09120123101'],'V3_H_Q12','Han13.32',scope='MATING_INTERFACE')
    dsm=['09670007576','09670007176','09670005576','09670008576','09670008176'];dsf=['09670007476','09670007276','09670005476','09670008476','09670008276']
    for gender,pns in [('PIN',dsm),('SOCKET',dsf)]:
        for pn,bounds in zip(pns,[(.09,.25),(.09,.25),(.13,.33),(.25,.52),(.25,.52)]):
            part('HARTING',pn,'CONTACT','D-Sub standard','V3_H_Q','Han13.40',contact_gender=gender,wire_min_mm2=bounds[0],wire_max_mm2=bounds[1],termination='CRIMP')
    for pn,gender,contacts in [('09120213001','PIN',dsm),('09120213101','SOCKET',dsf)]:
        part('HARTING',pn,'INSERT','Han Q High Density','V3_H_Q','Han13.40',positions=21,contact_gender=gender,shell_size='3 A',termination='CRIMP')
        rule('H_QHD_'+gender,'HARTING',[pn],contacts,'V3_H_Q','Han13.40')
    rule('H_QHD_MATE','HARTING',['09120213001'],['09120213101'],'V3_H_Q','Han13.40',scope='MATING_INTERFACE')
    rule('H_QHD_REJECT_HAND','HARTING',['09120213101'],df,'V3_H_Q','Han13.39-40',decision='NG',conditions='Q High Density uses standard D-Sub contacts, not Han D.')
    for pn,gender,power,signal in [('09140073001','PIN',['09320006104','09320006105','09320006107','09320006108'],dm),('09140073101','SOCKET',['09320006204','09320006205','09320006207','09320006208'],df)]:
        part('HARTING',pn,'INSERT','Han CD','V3_H_MOD','Han06.43-44',contact_gender=gender,termination='CRIMP',power_positions=3,signal_positions=4)
        for contact,nominal in zip(power,(1.5,2.5,4.,6.)):
            part('HARTING',contact,'CONTACT','Han C','V3_H_MOD','Han06.44',contact_gender=gender,wire_nominal_mm2=nominal,plating='SILVER',termination='CRIMP')
        rule('H_CD_POWER_'+gender,'HARTING',[pn],power,'V3_H_MOD','Han06.44',required={'cavity_group':'POWER'},conditions='Only three power cavities accept Han C; actual cavity designation required.')
        rule('H_CD_SIGNAL_'+gender,'HARTING',[pn],signal,'V3_H_MOD','Han06.44',required={'cavity_group':'SIGNAL'},conditions='Only four signal cavities accept Han D; actual cavity designation required.')
    part('HARTING','09120053101','INSERT','Han Q 5/0','V3_XP_CH','p.1 OEM mating kit',positions=5,contact_gender='SOCKET',termination='CRIMP')
    part('HARTING','09200030427','HOOD','Han 3A','V3_XP_CH','p.1 OEM mating kit')
    rule('H_Q5_XP_CONTACT','HARTING',['09120053101'],['09330006202'],'V3_XP_CH','p.1 OEM mating kit',conditions='Exact insert/contact specified together by equipment OEM XP Power. Electrical rating is not inferred.')
    rule('H_Q5_XP_HOOD','HARTING',['09120053101'],['09200030427'],'V3_XP_CH','p.1 OEM mating kit',scope='HOOD_INSERT')

    for pn,gender in [('SYM-001T-P0.6','PIN'),('SHF-001T-0.8BS','SOCKET')]:
        part('JST',pn,'CONTACT','SM','V3_J_SM','p.3',contact_gender=gender,wire_awg_set='22..28',wire_min_mm2=.08,wire_max_mm2=.33,insulation_min_mm=1.2,insulation_max_mm=1.8,termination='CRIMP')
    for n in (2,3,4,9):
        a=f'SMR-{n:02}V-N';b=f'SMP-{n:02}V-NC'
        for pn,gender in [(a,'PIN'),(b,'SOCKET')]:part('JST',pn,'CONNECTOR','SM','V3_J_SM','p.4',positions=n,pitch_mm=2.5,contact_gender=gender,termination='CRIMP')
        rule(f'J_SM_MATE_{n}','JST',[a],[b],'V3_J_SM','p.4',scope='MATING_INTERFACE')
        rule(f'J_SM_PIN_{n}','JST',[a],['SYM-001T-P0.6'],'V3_J_SM','pp.3-4')
        rule(f'J_SM_SOCKET_{n}','JST',[b],['SHF-001T-0.8BS'],'V3_J_SM','pp.3-4')
        rule(f'J_SM_WRONG_PIN_{n}','JST',[b],['SYM-001T-P0.6'],'V3_J_SM','pp.3-4',decision='NG')
        rule(f'J_SM_WRONG_SOCKET_{n}','JST',[a],['SHF-001T-0.8BS'],'V3_J_SM','pp.3-4',decision='NG')
    for suffix,awgs,lo,hi,od0,od1 in [('01','20..26',.13,.5,1.3,2.7),('41','16..20',.5,1.25,1.9,3.1)]:
        for stem,gender in [('SYM','PIN'),('SXF','SOCKET')]:part('JST',f'{stem}-{suffix}T-P0.7','CONTACT','XL','V3_J_XL','p.2 single-wire row',contact_gender=gender,wire_awg_set=awgs,wire_min_mm2=lo,wire_max_mm2=hi,insulation_min_mm=od0,insulation_max_mm=od1,termination='CRIMP')
    for pn,gender in [('XLR-02V','PIN'),('XLP-02V','SOCKET')]:part('JST',pn,'CONNECTOR','XL','V3_J_XL','p.3',positions=2,contact_gender=gender,termination='CRIMP')
    rule('J_XL_MATE','JST',['XLR-02V'],['XLP-02V'],'V3_J_XL','p.3',scope='MATING_INTERFACE')
    rule('J_XL_PIN','JST',['XLR-02V'],['SYM-01T-P0.7','SYM-41T-P0.7'],'V3_J_XL','pp.2-3')
    rule('J_XL_SOCKET','JST',['XLP-02V'],['SXF-01T-P0.7','SXF-41T-P0.7'],'V3_J_XL','pp.2-3')

    for a,b,n in [('0039012040','0039012041',4),('0039012060','0039012061',6),('0039012085','0039012086',8)]:
        for pn,gender in [(a,'SOCKET'),(b,'PIN')]:part('MOLEX',pn,'CONNECTOR','Mini-Fit Jr.','V3_M_MINI','p.2 plus exact retained SKU evidence',positions=n,pitch_mm=4.2,contact_gender=gender,termination='CRIMP')
        rule('M_MINI_MATE_'+str(n),'MOLEX',[a],[b],'V3_M_MINI','p.2 plus exact retained SKU evidence',scope='MATING_INTERFACE')
        rule('M_MINI_F_'+str(n),'MOLEX',[a],['0039000038'],'V3_M_MINI','p.2 5557 uses5556')
        rule('M_MINI_M_'+str(n),'MOLEX',[b],['0039000040'],'V3_M_MINI','p.2 5559 uses5558')
    for pn,gender in [('0039000038','SOCKET'),('0039000040','PIN')]:part('MOLEX',pn,'CONTACT','Mini-Fit Jr.','V3_M_MINI','p.2',contact_gender=gender,termination='CRIMP')
    for a,b,sid in [('0430250400','0430300007','V3_M_MICRO'),('0430200400','0430310007','V3_M_MICRO'),('0510210900','0500798100','V3_M_PICO'),('5055650400','5054311000','V3_M_LOCK')]:rule('M_USE_'+a,'MOLEX',[a],[b],sid,'p.1 family table plus exact retained SKU evidence')
    for a,b,sid in [('0430250400','0430200400','V3_M_MICRO'),('0510210900','0530470910','V3_M_PICO')]:rule('M_MATE_'+a,'MOLEX',[a],[b],sid,'p.1 family table plus exact retained SKU evidence',scope='MATING_INTERFACE')
    new=['0768230343','0768230344','1720630333','1720630334','1720631333','1720631334'];old=['0768230321','0768230322','1720630311','1720630312','1720631311','1720631312']
    for pns,awgs,generation in [(new,['12','14,16','12','14,16','12','14,16'],'NEW_TPA'),(old,['14,16','12','14,16','12','14,16','12'],'OLD_NON_TPA')]:
        for pn,awg in zip(pns,awgs):part('MOLEX',pn,'CONTACT','Mega-Fit','V3_M_MEGA','p.2',contact_gender='SOCKET',wire_awg_set=awg,plating='TIN' if pn.startswith('0768') else 'GOLD',generation=generation,termination='CRIMP')
    for pn,generation in [('1716920202','NEW_TPA'),('1716920102','OLD_NON_TPA'),('1700010102','OLD_NON_TPA')]:part('MOLEX',pn,'CONNECTOR','Mega-Fit','V3_M_MEGA','p.2',positions=2,contact_gender='SOCKET',generation=generation,termination='CRIMP')
    rule('M_MEGA_NEW','MOLEX',['1716920202'],new,'V3_M_MEGA','p.2 upper table')
    rule('M_MEGA_OLD','MOLEX',['1716920102','1700010102'],old,'V3_M_MEGA','p.2 lower table')
    rule('M_MEGA_REJECT_OLD','MOLEX',['1716920202'],old,'V3_M_MEGA','p.2 no old/new mixing',decision='NG')
    rule('M_MEGA_REJECT_NEW','MOLEX',['1716920102','1700010102'],new,'V3_M_MEGA','p.2 no old/new mixing',decision='NG')

    for n,conns in [(9,['17JE-13090-02-D1','17JE-23090-02-D1','17JE-13090-02-D1-A']),(15,['17JE-13150-02-D1','17JE-23150-02-D1','17JE-13150-02-D1-A']),(25,['17JE-13250-02-D1'])]:
        hoods=[f'17JE-{n:02}H-1C-CF']+([f'17JE-{n:02}H-1A-CF'] if n in (9,15) else [])
        for pn in conns:part('DDK',pn,'CONNECTOR','17JE solder','V3_D_HOOD','pp.2-3',positions=n,termination='SOLDER')
        for pn in hoods:part('DDK',pn,'HOOD','17JE Hood','V3_D_HOOD','pp.3-5',positions=n,thread='#4-40 UNC' if '-1C-' in pn else 'M2.6x0.45')
        rule('DDK_HOOD_'+str(n),'DDK',conns,hoods,'V3_D_HOOD','pp.2-3 applicability',scope='HOOD_INSERT',conditions='Hood/insert shell fit only; mating stud thread, cable OD and EMI termination separate. Integrated D8 hood versions excluded.')
    for poles in (3,4):
        for code,awgs,lo,hi,od0,od1,inc in [('3122','24,26',.14,.3,1.,1.2,'NO'),('2165','20,22',.3,.5,1.2,1.6,'YES')]:
            a=f'3710{poles}-{code}-000 FL';b=f'3730{poles}-{code}-000 FL'
            for pn,gender in [(a,'PIN'),(b,'SOCKET')]:part('3M',pn,'CONNECTOR','Mini-Clamp','V3_3M','p.4',positions=poles,pitch_mm=2.,contact_gender=gender,termination='IDC',wire_awg_set=awgs,wire_min_mm2=lo,wire_max_mm2=hi,wire_max_inclusive=inc,insulation_min_mm=od0,insulation_max_mm=od1)
            rule('3M_'+str(poles)+'_'+code,'3M',[a],[b],'V3_3M','p.4 paired ordering row',scope='MATING_INTERFACE')
    rule('O_SMPW_K','OMEGA',['SMPW-K-M'],['SMPW-K-F'],'V3_OMEGA','K male/female selector',scope='MATING_INTERFACE',conditions='K-type miniature interface only. Actual polarity, extension alloy and operating temperature are separate checks.')
    return dict(version=VERSION, sources=SOURCES, parts=list(parts.values()), rules=rules)
