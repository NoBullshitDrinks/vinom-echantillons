#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Consolidation mensuelle des échantillons et défauts -> 1 fichier Excel envoyé par Outlook (via Power Automate).
Deux entités, pilotées par ENTITE :
  - VINOM   : 3 onglets demandés par Yasmina (01/12/2026), regroupés par domaine avec code article et agent :
              1. Échantillons GDD2 ; 2. Échantillons hors GDD2 (Transvins, GDD1, autres, avec le lieu) ;
              3. Défauts (bouchonnés, casse…, avec le lieu et la nature) ; puis Synthèse par domaine et Par agent. -> Yasmina
  - PARDELA : saisie libre (Pays/Région, Domaine, Référence, Millésime). -> Yasmina + Alexandre

Env : ENTITE, WORKER_EXPORT_URL, EXPORT_KEY, PA_EMAIL_WEBHOOK_URL, MAIL_TO, MAIL_CC
Arg facultatif : mois 'YYYY-MM' (défaut = mois précédent).
"""
import os, sys, base64, io, datetime, requests, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
try:
    from resolve_codes import resolve as _resolve_code
except Exception:
    _resolve_code=None

def mois_precedent():
    t=datetime.date.today().replace(day=1)-datetime.timedelta(days=1); return t.strftime("%Y-%m")
MOIS   = sys.argv[1] if len(sys.argv)>1 and sys.argv[1] else mois_precedent()
ENTITE = os.environ.get("ENTITE","VINOM").upper()
EXPORT_URL=os.environ["WORKER_EXPORT_URL"]; EXPORT_KEY=os.environ["EXPORT_KEY"]

def fetch_rows():
    r=requests.get(EXPORT_URL,params={"mois":MOIS,"entite":ENTITE},headers={"X-Export-Key":EXPORT_KEY},timeout=30)
    r.raise_for_status(); d=r.json()
    if not d.get("ok"): raise SystemExit("Export refusé : "+str(d))
    return d["rows"]

HF=PatternFill('solid',start_color='1F4E79');HFo=Font(name='Arial',bold=True,size=10,color='FFFFFF');HA=Alignment('center','center',wrap_text=True)
HFP=PatternFill('solid',start_color='6d2144')
SUB=PatternFill('solid',start_color='D9E1F2');SUBo=Font(name='Arial',bold=True,size=10)
SUBP=PatternFill('solid',start_color='efdfe6')
TOT=PatternFill('solid',start_color='FFE699');TOTo=Font(name='Arial',bold=True,size=11)
MISS=PatternFill('solid',start_color='FCE4D6')
CELL=Font(name='Arial',size=10);WR=Alignment(wrap_text=True,vertical='center')
TH=Side(border_style='thin',color='BFBFBF');BD=Border(TH,TH,TH,TH);EU='#,##0.00 €'
def sh(ws,r,n,fill=HF):
    for c in range(1,n+1):
        x=ws.cell(row=r,column=c);x.fill=fill;x.font=HFo;x.alignment=HA;x.border=BD
def sr(ws,r,n,fill=None,font=None,wrap=()):
    for c in range(1,n+1):
        x=ws.cell(row=r,column=c);x.font=font or CELL;x.border=BD
        if fill:x.fill=fill
        if c in wrap:x.alignment=WR

import re
COUNTS=(0,0,0)
def parse_note(c):
    """Commentaire de la page -> (lieu, motif, défaut, commentaire nettoyé).
       Nouveau format : « [Défaut : Casse] [Lieu : GDD1] note ». Ancien format : « Enlèvement Transvins — note »."""
    c=str(c or '').strip(); lieu,motif,de='GDD2','Échantillon',''
    m=re.search(r'\[\s*D[ée]faut\s*:\s*([^\]]*)\]',c)
    if m: motif,de=('Défaut',m.group(1).strip() or 'Défaut'); c=c.replace(m.group(0),'')
    m=re.search(r'\[\s*Lieu\s*:\s*([^\]]*)\]',c)
    if m: lieu=m.group(1).strip() or 'GDD2'; c=c.replace(m.group(0),'')
    m=re.match(r'^\s*Enl[èe]vement Transvins\s*(?:—\s*)?',c)
    if m: lieu='Transvins'; c=c[m.end():]
    return lieu,motif,de,re.sub(r'\s+',' ',c).strip(' —')

def detail_sheet(wb,name,title,g,extra):
    """Onglet détaillé par domaine (sous-totaux, total, prix et montant d'avoir à compléter). extra = [(titre, colonne, largeur)]."""
    det=wb.create_sheet(name)
    H=['N° Fourn.','Domaine / Fournisseur','Code article (Vinistoria)','Article','Région']+[e[0] for e in extra]+['Agent','Commentaire','Qté','Prix Brut HT','Montant avoir HT']
    n=len(H); L=get_column_letter
    det['A1']=title; det['A1'].font=Font(name='Arial',bold=True,size=14,color='1F4E79'); det.merge_cells(f'A1:{L(n)}1')
    det['A2']=f"{MOIS} – consolidé de tous les agents – quantités cumulées."; det['A2'].font=Font(name='Arial',italic=True,size=9,color='595959'); det.merge_cells(f'A2:{L(n)}2')
    for i,h in enumerate(H,1):det.cell(row=4,column=i,value=h)
    sh(det,4,n); cq,cp,cm=n-2,n-1,n; Q,P,M=L(cq),L(cp),L(cm)
    widths=[9,28,22,42,16]+[e[2] for e in extra]+[26,26,7,12,15]
    for i,w in enumerate(widths,1):det.column_dimensions[L(i)].width=w
    det.row_dimensions[4].height=26; det.freeze_panes='A5'
    if g is None or not len(g):
        det.cell(row=5,column=2,value='Aucune ligne ce mois-ci.').font=Font(name='Arial',italic=True,size=10,color='595959'); return
    r=5; drows=[]
    nfs=sorted(g['nf'].dropna().unique().tolist())+([float('nan')] if g['nf'].isna().any() else [])
    for nf in nfs:
        sub=(g[g['nf'].isna()] if pd.isna(nf) else g[g['nf']==nf]).sort_values(['article','agent_nom']); st=r
        for _,x in sub.iterrows():
            code=str(x['code']).strip()
            vals=['' if pd.isna(x['nf']) else int(x['nf']),x['four'],code if code else "⚠ hors tarif – à identifier",x['article'],x['region']]+[x[e[1]] for e in extra]+[x['agent_nom'],x['commentaire'],int(x['qte'])]
            for i,v in enumerate(vals,1): det.cell(row=r,column=i,value=v)
            det.cell(row=r,column=cm,value=f'=IF({P}{r}="","",{Q}{r}*{P}{r})')
            sr(det,r,n,fill=None if code else MISS,wrap=(4,6+len(extra),7+len(extra)))
            if code: det.cell(row=r,column=3).font=Font(name='Arial',size=10,bold=True)
            det.cell(row=r,column=cp).number_format=EU; det.cell(row=r,column=cm).number_format=EU
            drows.append(r); r+=1
        det.cell(row=r,column=2,value=f"Sous-total – {sub.iloc[0]['four']}")
        det.cell(row=r,column=cq,value=f'=SUM({Q}{st}:{Q}{r-1})'); det.cell(row=r,column=cm,value=f'=SUM({M}{st}:{M}{r-1})')
        sr(det,r,n,fill=SUB,font=SUBo); det.cell(row=r,column=cm).number_format=EU; r+=1
    det.cell(row=r,column=2,value='TOTAL GÉNÉRAL')
    det.cell(row=r,column=cq,value='=SUM('+','.join(f'{Q}{i}' for i in drows)+')')
    det.cell(row=r,column=cm,value='=SUM('+','.join(f'{M}{i}' for i in drows)+')')
    sr(det,r,n,fill=TOT,font=TOTo); det.cell(row=r,column=cm).number_format=EU

def build_excel_vinom(rows):
    df=pd.DataFrame(rows)
    if df.empty: raise SystemExit(f"Aucun échantillon VINOM pour {MOIS}.")
    df['qte']=pd.to_numeric(df['qte'],errors='coerce').fillna(0).astype(int)
    df['nf']=pd.to_numeric(df['nf'],errors='coerce')
    for c in ['agent_nom','agent','commentaire']:
        if c not in df.columns: df[c]=''
        df[c]=df[c].fillna('')
    # --- Résolution auto des codes hors-tarif (prudente, n'invente jamais) ---
    if _resolve_code is not None:
        df['code']=df['code'].fillna('').astype(str)
        for i,row in df.iterrows():
            code=str(row['code']).strip()
            if code: continue   # déjà au tarif
            nf_r,code_r,note=_resolve_code(str(row['four']),str(row['article']))
            def _nfint(v):
                try: return int(str(v).strip())
                except: return None
            if code_r:
                df.at[i,'code']=code_r
                n=_nfint(nf_r)
                if n is not None: df.at[i,'nf']=n
            elif nf_r:
                n=_nfint(nf_r)
                if n is not None: df.at[i,'nf']=n
            if note:
                ex=str(row['commentaire']).strip()
                df.at[i,'commentaire']=(ex+' | ' if ex else '')+'[Code auto] '+note
        df['nf']=pd.to_numeric(df['nf'],errors='coerce')
    # --- Type (échantillon / défaut), nature du défaut et lieu, lus dans le commentaire ---
    lieux,motifs,defs,coms=[],[],[],[]
    for _,row in df.iterrows():
        li,mo,de,co=parse_note(row.get('commentaire',''))
        lieux.append(row.get('lieu') or li); motifs.append(row.get('motif') or mo); defs.append(row.get('defaut') or de); coms.append(co)
    df['lieu'],df['motif'],df['defaut'],df['commentaire']=lieux,motifs,defs,coms
    df['code']=df['code'].fillna('').astype(str)
    for c in ['region','four','article']:
        df[c]=df[c].fillna('')
    keys=['motif','nf','four','code','article','region','agent_nom','lieu','defaut','commentaire']
    g=df.groupby(keys,dropna=False,as_index=False)['qte'].sum()
    ech=g[g['motif']!='Défaut']; dfx=g[g['motif']=='Défaut']
    e_gdd2=ech[ech['lieu']=='GDD2']; e_aut=ech[ech['lieu']!='GDD2']
    wb=Workbook();wb.remove(wb.active)
    detail_sheet(wb,'1. Échantillons GDD2',f'ÉCHANTILLONS PRÉLEVÉS À GDD2 – {MOIS} – avoirs à demander par domaine',e_gdd2,[])
    detail_sheet(wb,'2. Échantillons hors GDD2',f'ÉCHANTILLONS PRÉLEVÉS HORS GDD2 (Transvins, GDD1, autres) – {MOIS} – par domaine',e_aut,[('Lieu','lieu',14)])
    detail_sheet(wb,'3. Défauts',f'DÉFAUTS (bouchonnés, casse…) – {MOIS} – par domaine, avec le lieu',dfx,[('Lieu','lieu',14),('Nature du défaut','defaut',18)])
    # synthèse par domaine : une colonne par catégorie
    syn=wb.create_sheet('Synthèse par domaine')
    syn['A1']=f'SYNTHÈSE PAR DOMAINE – {MOIS} – bouteilles par catégorie'
    syn['A1'].font=Font(name='Arial',bold=True,size=14,color='1F4E79');syn.merge_cells('A1:F1')
    H1=['N° Fourn.','Domaine / Fournisseur','Échantillons GDD2','Échantillons hors GDD2','Défauts','Total']
    for i,h in enumerate(H1,1):syn.cell(row=3,column=i,value=h)
    sh(syn,3,len(H1))
    t=pd.concat([e_gdd2.assign(cat='a'),e_aut.assign(cat='b'),dfx.assign(cat='c')])
    pv=t.pivot_table(index=['nf','four'],columns='cat',values='qte',aggfunc='sum',fill_value=0,dropna=False).reset_index() if len(t) else pd.DataFrame(columns=['nf','four'])
    for c in 'abc':
        if c not in pv.columns: pv[c]=0
    pv['tot']=pv['a']+pv['b']+pv['c']; pv=pv[pv['tot']>0].sort_values('tot',ascending=False)
    r=4
    for _,x in pv.iterrows():
        syn.cell(row=r,column=1,value='' if pd.isna(x['nf']) else int(x['nf'])); syn.cell(row=r,column=2,value=x['four'])
        for j,c in enumerate('abc',3): syn.cell(row=r,column=j,value=int(x[c]) or None)
        syn.cell(row=r,column=6,value=f'=SUM(C{r}:E{r})'); sr(syn,r,len(H1)); r+=1
    syn.cell(row=r,column=2,value='TOTAL')
    for j,L in enumerate('CDEF',3): syn.cell(row=r,column=j,value=f'=SUM({L}4:{L}{r-1})')
    sr(syn,r,len(H1),fill=TOT,font=TOTo)
    for i,w in enumerate([9,40,16,18,10,10],1):syn.column_dimensions[get_column_letter(i)].width=w
    syn.freeze_panes='A4'
    ag=wb.create_sheet('Par agent')
    ag['A1']=f'ANALYSE – Relevés par agent ({MOIS})'
    ag['A1'].font=Font(name='Arial',bold=True,size=12,color='1F4E79');ag.merge_cells('A1:D1')
    for i,h in enumerate(['Agent','Échantillons (bt)','Défauts (bt)','Nb lignes'],1):ag.cell(row=3,column=i,value=h)
    sh(ag,3,4)
    df['_e']=df['qte'].where(df['motif']!='Défaut',0); df['_d']=df['qte'].where(df['motif']=='Défaut',0)
    a=df.groupby(['agent','agent_nom'],as_index=False).agg(e=('_e','sum'),d=('_d','sum'),n=('qte','count')).sort_values('e',ascending=False)
    r=4
    for _,x in a.iterrows():
        ag.cell(row=r,column=1,value=f"{x['agent_nom']} ({x['agent']})" if x['agent'] else x['agent_nom'])
        ag.cell(row=r,column=2,value=int(x['e']));ag.cell(row=r,column=3,value=int(x['d']));ag.cell(row=r,column=4,value=int(x['n']));sr(ag,r,4);r+=1
    for i,w in enumerate([44,16,12,10],1):ag.column_dimensions[get_column_letter(i)].width=w
    ag.freeze_panes='A4'
    global COUNTS
    COUNTS=(int(e_gdd2['qte'].sum()),int(e_aut['qte'].sum()),int(dfx['qte'].sum()))
    bio=io.BytesIO();wb.save(bio);return bio.getvalue()

def build_excel_pardela(rows):
    df=pd.DataFrame(rows)
    if df.empty: raise SystemExit(f"Aucun échantillon PARDELA pour {MOIS}.")
    df['qte']=pd.to_numeric(df['qte'],errors='coerce').fillna(0).astype(int)
    for c in ['region','four','code','millesime']:
        if c not in df.columns: df[c]=''
        df[c]=df[c].fillna('')
    g=df.groupby(['four','code','millesime','region'],as_index=False)['qte'].sum()
    SRC=f"Échantillons PARDELA – {MOIS} – vins stockés à GDD2 – quantités cumulées."
    wb=Workbook();wb.remove(wb.active)
    det=wb.create_sheet('Détail par domaine')
    det['A1']='ÉCHANTILLONS PARDELA À RÉCLAMER EN AVOIR – par domaine'
    det['A1'].font=Font(name='Arial',bold=True,size=14,color='6d2144');det.merge_cells('A1:E1')
    det['A2']=SRC;det['A2'].font=Font(name='Arial',italic=True,size=9,color='595959');det.merge_cells('A2:E2')
    H=['Pays / Région','Domaine','Référence','Millésime','Qté']
    for i,h in enumerate(H,1):det.cell(row=4,column=i,value=h)
    sh(det,4,len(H),fill=HFP);r=5;drows=[]
    for dom in sorted(g['four'].unique()):
        sub=g[g['four']==dom].sort_values('code');st=r
        for _,x in sub.iterrows():
            det.cell(row=r,column=1,value=x['region']);det.cell(row=r,column=2,value=x['four'])
            det.cell(row=r,column=3,value=x['code']);det.cell(row=r,column=4,value=x['millesime']);det.cell(row=r,column=5,value=int(x['qte']))
            sr(det,r,len(H));drows.append(r);r+=1
        det.cell(row=r,column=2,value=f"Sous-total – {dom}");det.cell(row=r,column=5,value=f'=SUM(E{st}:E{r-1})')
        sr(det,r,len(H),fill=SUBP,font=SUBo);r+=1
    det.cell(row=r,column=2,value='TOTAL GÉNÉRAL');det.cell(row=r,column=5,value='=SUM('+','.join(f'E{i}'for i in drows)+')')
    sr(det,r,len(H),fill=TOT,font=TOTo)
    for i,w in enumerate([26,28,34,12,8],1):det.column_dimensions[get_column_letter(i)].width=w
    det.freeze_panes='A5'
    syn=wb.create_sheet('Synthèse par domaine');wb.move_sheet('Synthèse par domaine',-(len(wb.sheetnames)-1))
    syn['A1']=f'ÉCHANTILLONS PARDELA {MOIS} – synthèse par domaine'
    syn['A1'].font=Font(name='Arial',bold=True,size=14,color='6d2144');syn.merge_cells('A1:C1')
    for i,h in enumerate(['Domaine','Nb réfs','Nb bouteilles'],1):syn.cell(row=3,column=i,value=h)
    sh(syn,3,3,fill=HFP)
    s=g.groupby('four',as_index=False).agg(refs=('code','nunique'),bts=('qte','sum')).sort_values('bts',ascending=False)
    r=4
    for _,x in s.iterrows():
        syn.cell(row=r,column=1,value=x['four']);syn.cell(row=r,column=2,value=int(x['refs']));syn.cell(row=r,column=3,value=int(x['bts']));sr(syn,r,3);r+=1
    syn.cell(row=r,column=1,value='TOTAL');syn.cell(row=r,column=2,value=f'=SUM(B4:B{r-1})');syn.cell(row=r,column=3,value=f'=SUM(C4:C{r-1})')
    sr(syn,r,3,fill=TOT,font=TOTo)
    for i,w in enumerate([32,10,14],1):syn.column_dimensions[get_column_letter(i)].width=w
    syn.freeze_panes='A4'
    bio=io.BytesIO();wb.save(bio);return bio.getvalue()

def send_via_powerautomate(xlsx_bytes):
    fname=f"Echantillons_{ENTITE}_{MOIS}_consolide.xlsx" if ENTITE=="PARDELA" else f"Echantillons_defauts_{ENTITE}_{MOIS}_consolide.xlsx"
    if ENTITE=="PARDELA":
        subject=f"Échantillons PARDELA à réclamer – {MOIS}"
        body=(f"Bonjour,<br><br>Ci-joint le relevé consolidé des échantillons <b>PARDELA</b> prélevés à GDD2 "
              f"en {MOIS}, regroupé par domaine.<br>Merci de réclamer les avoirs à chaque domaine.<br><br>Bien à vous.")
    else:
        a,b,c=COUNTS
        subject=f"Échantillons et défauts à réclamer – {MOIS} (consolidé tous agents)"
        body=(f"Bonjour Yasmina,<br><br>Ci-joint le relevé consolidé de {MOIS}, tous agents confondus, en trois onglets "
              f"regroupés par domaine (colonne Agent sur chaque ligne) :<br>"
              f"1. Échantillons GDD2 : {a} bouteille(s)<br>2. Échantillons hors GDD2 (Transvins, GDD1, autres) : {b} bouteille(s)<br>"
              f"3. Défauts (bouchonnés, casse…), avec le lieu : {c} bouteille(s)<br>"
              f"Un onglet « Synthèse par domaine » totalise les trois.<br><br>Merci de réclamer les avoirs à chaque domaine.<br><br>Bien à toi.")
    payload={"to":os.environ["MAIL_TO"],"cc":os.environ.get("MAIL_CC",""),
             "subject":subject,"body":body,"filename":fname,"contentBase64":base64.b64encode(xlsx_bytes).decode()}
    r=requests.post(os.environ["PA_EMAIL_WEBHOOK_URL"],json=payload,timeout=60);r.raise_for_status()
    print(f"[{ENTITE}] Power Automate:",r.status_code,"->",fname,"à",payload["to"],("+ "+payload["cc"] if payload["cc"] else ""))

if __name__=="__main__":
    rows=fetch_rows(); print(f"[{ENTITE}] {MOIS}: {len(rows)} lignes récupérées.")
    xls=build_excel_pardela(rows) if ENTITE=="PARDELA" else build_excel_vinom(rows)
    send_via_powerautomate(xls); print(f"[{ENTITE}] Fichier consolidé transmis à Power Automate.")
