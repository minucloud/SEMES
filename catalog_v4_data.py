"""Reviewed exact catalogue rows. Catalogue scope is not final design approval."""
VERSION='2026-12-23.closed-loop-v4'
TE='TE Connectivity'; AM='AMPHENOL'; JST='JST'
SOURCES={
'TE_HDC':(TE,'Heavy Duty Connectors','https://www.farnell.com/datasheets/4601593.pdf','pp.12,27,48,49,64; manufacturer-authored distributor mirror'),
'AM_RT12':(AM,'RT06122SNH drawing and contact tables','https://www.amphenol-sine.com/pdf/datasheet/RT06122SNH.pdf','pp.1-3, drawing B3 and included terminal tables'),
'AM_RM':(AM,'RT / RT0W catalogue','https://www.amphenol.co.jp/military/catalog/RT.pdf','PDF p.14 size12 backshell ordering table'),
'AM_BACK':(AM,'RT0B-12CG-NS1 drawing','https://www.amphenol-industrial.de/media/pages/produkte/eco-mate/rt360/endhulse-rt0b12cgns1/6347e8dcb1-1711106755/cdr-c-users-nlang-nextcloud-desktop-amphenol-projekte-website-content-product-documents-data-ecomate-rm-cdr-rt0b-12cg-ns1.pdf','p.1, A1 2017-06-29'),
'AM_PRODUCT':(AM,'RT06122SNH exact product','https://www.amphenol-sine.com/RT06122SNH-Plug-Female-4-Contacts-Contact-Sizes-25mm-20-23A-5A500V-Shell-Size-12_p_6366.html','SPECIFICATIONS / Mating Parts'),
'JST_J300':(JST,'JFA J300 catalogue','https://www.jst-mfg.com/product/pdf/eng/eJFA-J300.pdf?6b2b7ead91758','pp.1,4,16-17 common contacts, tooling and J320S housings'),
'YEONHO_20017':('연호전자','20017 official catalogue','https://www.yeonho.com/app/product/ca/20017-NN.pdf','pp.1-7 mating view and exact ordering tables'),
'TE_3200':(TE,'1-178128-3 exact product','https://www.te.com/en/product-1-178128-3.html','Product description / Features'),
'TE_4200':(TE,'1-1747276-3 exact product','https://www.te.com/en/product-1-1747276-3.html','Product description / Features'),
'TE_5200':(TE,'1-179958-2 exact product','https://www.te.com/en/product-1-179958-2.html','Product description / Features'),
}

def reviewed_catalogue():
    parts={};facts=[];relations=[]
    def part(maker,pn,kind,family,sid,page,aliases=(),**values):
        p=parts.setdefault((maker,pn),dict(manufacturer=maker,part_number=pn,category=kind,family=family,source_id=sid,source_location=page,aliases=[]))
        p['aliases']=list(dict.fromkeys(p['aliases']+list(aliases)))
        for field,value in values.items():facts.append(dict(manufacturer=maker,part_number=pn,field=field,value=value,source_id=sid,source_location=page))
    def rel(maker,a,b,scope,sid,page,note,decision='OK',required=None):
        relations.append(dict(manufacturer=maker,a=a,b=b,scope=scope,source_id=sid,source_location=page,conditions=note,decision=decision,required=required or {}))
    part(AM,'RT06122SNH','CONNECTOR','ecomate RM 12-4 (2+2)','AM_RT12','p.1',positions=4,power_positions=2,signal_positions=2,shell_size='12',contact_gender='SOCKET',keying='N',housing_style='PLUG',termination='CRIMP',catalog_voltage_V=500,voltage_basis='AC/DC',temp_min_C=-40,temp_max_C=105,rear_thread='11/16-24UNEF',rear_thread_gender='EXTERNAL',material='Nickel plated zinc alloy',mating_cycles_min=500,insulation_resistance_min_mohm=5000,ip_condition='IP67 when fully mated')
    for pn,style in [('RT00122PNH','SQUARE_FLANGE_RECEPTACLE'),('RT07122PNH','JAM_NUT_RECEPTACLE')]:
        part(AM,pn,'CONNECTOR','ecomate RM 12-4 (2+2)','AM_PRODUCT','Mating Parts, literal base PN',positions=4,shell_size='12',contact_gender='PIN',keying='N',housing_style=style,termination='CRIMP')
        rel(AM,'RT06122SNH',pn,'MATING_INTERFACE','AM_PRODUCT','Mating Parts','Exact base N-key counterpart. Suffix variants, seals and electrical conditions separate.')
    contacts=[]
    for gauge,awgs,lo,hi in [('20','20..22',.34,.5),('24','24..26',.13,.25),('28','28..30',.05,.08)]:
        for suffix,plating,thickness in [('F','GOLD_FLASH',None),('G5','GOLD',.127),('G10','GOLD',.254),('G15','GOLD',.381),('G30','GOLD',.762)]:
            for prefix,gender,form in [('MP','PIN','MACHINED'),('MS','SOCKET','MACHINED'),('SP','PIN','STAMPED_FORMED'),('SS','SOCKET','STAMPED_FORMED')]:
                pn=prefix+gauge+('W23' if prefix[0]=='M' else 'W2')+suffix
                kw=dict(contact_gender=gender,contact_size_mm=1.,contact_size='20',wire_awg_set=awgs,wire_min_mm2=.14 if gauge=='24' and form=='STAMPED_FORMED' else lo,wire_max_mm2=hi,plating=plating,manufacturing_form=form,termination='CRIMP',crimp_tool='MFX-3959 / MFX-3960' if form=='MACHINED' else 'MFX-3958 / MFX-3957')
                if thickness is not None:kw['plating_thickness_um']=thickness
                part(AM,pn,'CONTACT','ecomate size20','AM_RT12','p.2 exact contact table',**kw);contacts.append((pn,gender,form))
                for home in (['RT06122SNH'] if gender=='SOCKET' else ['RT00122PNH','RT07122PNH']):rel(AM,home,pn,'CONTACT_ELIGIBILITY','AM_RT12','pp.1-2','Eligible only for the two size20 signal cavities. Actual cavity assignment, wire/crimp and plating pairing remain separate.')
    for pn,gender in [('SS12A1T','SOCKET'),('SP12A1T','PIN')]:
        part(AM,pn,'CONTACT','ecomate size12','AM_RT12','p.3 contact/tool table',contact_gender=gender,contact_size_mm=2.5,contact_size='12',wire_awg_set='12..14',wire_min_mm2=2.5,wire_max_mm2=3.5,plating='TIN',termination='CRIMP',manufacturing_form='STAMPED_FORMED',crimp_tool='MFX-3962')
        for home in (['RT06122SNH'] if gender=='SOCKET' else ['RT00122PNH','RT07122PNH']):rel(AM,home,pn,'CONTACT_ELIGIBILITY','AM_RT12','pp.1,3','Eligible only for the two 2.5mm power cavities, not the size20 signal cavities. Actual cavity assignment and crimp separate.')
    for pn,kind,size in [('QXRT20','EXTRACTION',1.),('MFX-3959','CRIMP_MACHINED',1.),('MFX-3960','PNEUMATIC_CRIMP_MACHINED',1.),('MFX-3958','CRIMP_STAMPED',1.),('MFX-3957','DIE_STAMPED',1.),('QXRT12S','EXTRACTION',2.5),('MFX-3962','CRIMP_STAMPED',2.5)]:part(AM,pn,'TOOL','ecomate tooling','AM_RT12','pp.2-3 tooling tables',tool_type=kind,contact_size_mm=size)
    for pn,gender,form in contacts:
        for tool in (['QXRT20','MFX-3959','MFX-3960'] if form=='MACHINED' else ['QXRT20','MFX-3958','MFX-3957']):rel(AM,pn,tool,'TOOL_SELECTION','AM_RT12','p.2','Listed tool; locator, calibration, setup and crimp verification required.','UNKNOWN')
    for pn in ['SS12A1T','SP12A1T']:
        for tool in ['QXRT12S','MFX-3962']:rel(AM,pn,tool,'TOOL_SELECTION','AM_RT12','p.3','Listed size12 tool; process validation required.','UNKNOWN')
    part(AM,'RT0B-12CG-NS1','BACKSHELL','ecomate RM shell12','AM_BACK','p.1',shell_size='12',rear_thread='11/16-24UNEF',rear_thread_gender='INTERNAL',clamp_min_mm=6.5,clamp_max_mm=10.,entry='90_DEGREE',material='Zinc alloy')
    rel(AM,'RT06122SNH','RT0B-12CG-NS1','BACKSHELL_FIT','AM_RM','size12 accessory table; exact rear-interface drawings','RM size12 accessory with exact 11/16-24 UNEF rear interface. Cable clamping, seals, shielding and IP performance separate.')
    frames={}
    for shell,n,stem,alias,a,b in [('H24B',6,'024','H24BN-T6',104,111),('H16B',4,'016','H16BN-T4',77.5,84.5),('H10B',3,'010','H10BN-T3',57,64.1),('H6B',2,'006','H6BN-T2',44,51),('H10A',1,'910','H10A-T1',49.5,56.5)]:
        frames[shell]=[]
        for suffix,digit,gender in [('M','1','PIN'),('F','2','SOCKET')]:
            pn=alias+'-'+suffix;code='T207'+stem+'4'+digit+'01-000'
            part(TE,pn,'FRAME','HMN regular frame','TE_HDC','p.27',aliases=[code],shell_size=shell,module_capacity=n,contact_gender=gender,dimension_a_mm=a,dimension_b_mm=b);frames[shell].append((pn,gender))
    hood_rows='''H16B-TS-RO-M20 T1310160120-000
H16B-TS-RO-PG21 T1310160121-000
H16B-TS-RO-M25 T1310160125-000
H16B-TS-RO-M32 T1310160132-000
H16B-TSH-RO-PG21 T1330160121-000
H16B-TSH-RO-M25 T1330160125-000
H16B-TSH-RO-PG29 T1330160129-000
H16B-TSH-RO-M32 T1330160132-000
H16B-TSH-RO-M40 T1330160140-000
H16B-TG-RO-PG21 T1320160121-000
H16B-TG-RO-PG13 T1320160113-000
H16B-TG-RO-M25 T1320160125-000
H16B-TG-RO-M32 T1320160132-000
H16B-TGH-RO-PG21 T1340160121-000
H16B-TGH-RO-M25 T1340160125-000
H16B-TGH-RO-PG29 T1340160129-000
H16B-TGH-RO-M32 T1340160132-000
H16B-TGH-RO-M40 T1340160140-000
H16B-TBF-LB-PG21 T1730163121-000
H16B-TBF-LB-M25 T1730163125-000
H16B-TBF-LB-M32 T1730163132-000
H16B-TBFH-LB-PG21 T1770162121-000
H16B-TBFH-LB-PG29 T1770162129-000
H16B-TBFH-LB-M32 T1770162132-000'''
    base_rows='''H16B-AGS-LB T1500162000-000
H16B-AG-LB T1500163000-000
H16B-ADS-LB T1510162000-000
H16B-ADMS-LB T1510162001-000
H16B-AD-LB T1510163000-000
H16B-ADM-LB T1510163001-000
H16B-SGR-LB-PG21 T1610163121-000
H16B-SGR-LB-M25 T1610163125-000
H16B-SGRH-LB-PG21 T1650163121-000
H16B-SGRH-LB-PG29 T1650163129-000
H16B-SGRH-LB-M32 T1650163132-000
H16B-SGRH-LB-M25 T1650163125-000'''
    for text,kind in [(hood_rows,'HOOD'),(base_rows,'HOUSING')]:
        for line in text.splitlines():
            pn,code=line.split();kw=dict(shell_size='H16B')
            if kind=='HOOD':kw['entry']='SIDE' if '-TS' in pn else 'TOP' if '-TG' in pn else 'COUPLER'
            else:kw['mounting_type']='SURFACE' if '-SGR' in pn else 'BULKHEAD'
            thread=pn.split('-')[-1]
            if thread.startswith(('PG','M')):kw['thread_nominal']='PG13.5' if thread=='PG13' else thread
            part(TE,pn,kind,'H16B enclosure','TE_HDC','p.64 exact row',aliases=[code],**kw)
            for frame,gender in frames['H16B']:rel(TE,frame,pn,'FRAME_HOOD','TE_HDC','pp.27,64','Regular HMN frame/enclosure mounting only; outer locking, wire space, gland seals and complete module layout separate.')
    for shell,fs in frames.items():
        for frame,gender in fs:
            for stem in ['HMN-004','HMN-012','HMN-017']:rel(TE,stem+('-M' if gender=='PIN' else '-F'),frame,'MODULE_FRAME','TE_HDC','pp.12,27','Regular HMN module mounting; full slot occupancy and mating layout separate.')
    for pn,family,n,pitch,sid in [('1-178128-3','Dynamic D3200',3,5.08,'TE_3200'),('1-1747276-3','Dynamic D4200',3,6.35,'TE_4200'),('1-179958-2','Dynamic D5200S',2,10.16,'TE_5200')]:part(TE,pn,'CONNECTOR',family,sid,'Exact description / Features',positions=n,rows=1,pitch_mm=pitch,contact_gender='SOCKET',housing_style='RECEPTACLE',termination='CRIMP')
    jf=[];jm=[]
    for size,awgs,lo,hi,od0,od1,loose in [('002','24..28',.08,.20,.8,1.4,'B'),('01','20..24',.2,.5,1.2,2.6,'B'),('41','16..20',.5,1.25,1.8,2.8,'L'),('71','14..16',1.25,2.,2.4,3.4,'B')]:
        for gender,letter,ending,target in [('SOCKET','F','P2.0',jf),('PIN','M','M2.0N',jm)]:
            for prefix,form in [('S','STRIP'),(loose,'LOOSE')]:
                pn=prefix+'F3'+letter+'-'+size+'GF-'+ending
                part(JST,pn,'CONTACT','JFA J300','JST_J300','p.4 exact GF terminal table',contact_gender=gender,wire_awg_set=awgs,wire_min_mm2=lo,wire_max_mm2=hi,insulation_min_mm=od0,insulation_max_mm=od1,plating='GOLD',plating_thickness_um=.38,material='Copper alloy',termination='CRIMP',packaging_form=form);target.append(pn)
    for n in range(1,7):
        for key in ['X','Y']:
            rec=f'F32FSS-{n:02}V-K{key}'
            part(JST,rec,'CONNECTOR','JFA J320S','JST_J300','p.16',positions=n,pitch_mm=5.08,rows=1,contact_gender='SOCKET',keying=key,termination='CRIMP',material='Glass-filled PBT',flammability='UL94V-0')
            for contact in jf:rel(JST,rec,contact,'CONTACT_FIT','JST_J300','pp.1,4,16','Common J300 receptacle contact. Wire/crimp and current separate.')
            if n>4:continue
            for stem,style in [('F32MSF','FREE_HANGING'),('F32MSP','PANEL')]:
                mate=f'{stem}-{n:02}V-K{key}'
                part(JST,mate,'CONNECTOR','JFA J320S','JST_J300','pp.16-17',positions=n,pitch_mm=5.08,rows=1,contact_gender='PIN',keying=key,termination='CRIMP',material='Glass-filled PBT',mounting_type=style)
                rel(JST,rec,mate,'MATING_INTERFACE','JST_J300','pp.16-17','Exact positions/key match; contact finish and electrical loading separate.')
                for contact in jm:rel(JST,mate,contact,'CONTACT_FIT','JST_J300','pp.1,4,16-17','Common J300 tab contact; wire/crimp and finish pairing separate.')
    maker='연호전자'
    part(maker,'20017TS','CONTACT','20017','YEONHO_20017','pp.2,7',contact_gender='SOCKET',wire_awg_set='26..28',plating='TIN',material='Copper alloy',termination='CRIMP')
    for n in [2,4,6,8,10,12,14,16]:
        housing=f'20017HS-{n:02}'
        part(maker,housing,'CONNECTOR','20017','YEONHO_20017','pp.1-2,6',positions=n,rows=1,pitch_mm=2.,contact_gender='SOCKET',termination='CRIMP',housing_style='RECEPTACLE',material='PA',catalog_voltage_V=125,catalog_current_A=2,temp_min_C=-25,temp_max_C=85,voltage_basis='AC/DC; catalogue assembly conditions')
        rel(maker,housing,'20017TS','CONTACT_FIT','YEONHO_20017','p.7 Housing Name','Exact applicable terminal; insulation OD and production crimp setup need separate confirmation.')
        for stem,style in [('20017WS','VERTICAL'),('20017WR','RIGHT_ANGLE')]:
            header=f'{stem}-{n:02}A00'
            part(maker,header,'CONNECTOR','20017','YEONHO_20017','pp.1-4',positions=n,rows=1,pitch_mm=2.,contact_gender='PIN',termination='WAVE_SOLDER',mounting_orientation=style,material='PA',plating='TIN',catalog_voltage_V=125,catalog_current_A=2,temp_min_C=-25,temp_max_C=85,voltage_basis='AC/DC; catalogue conditions')
            rel(maker,housing,header,'MATING_INTERFACE','YEONHO_20017','p.1 Mating View; pp.3-4,6','Exact same-circuit connector/header; PCB footprint and actual electrical load separate.')
    return dict(version=VERSION,sources=SOURCES,parts=list(parts.values()),facts=facts,relations=relations)
