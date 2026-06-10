import pandas as pd
import re
from reportlab.lib.pagesizes import landscape, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

INPUT_FILE = "input.xlsx"
OUTPUT_FILE = "dagplanning_kortrijk.pdf"
BUSPALEN = [1,2,3,4]


def extract_time(text):
    if pd.isna(text): return ""
    text = str(text)
    m = re.search(r'(\d{2}u\d{2}-\d{2}u\d{2})', text)
    if m: return m.group(1)
    m2 = re.search(r'(\d{2}u\d{2})', text)
    if m2: return m2.group(1)
    return ""


def to_minutes(t):
    if t == "": return None
    m = re.match(r'(\d{2})u(\d{2})', t)
    if m: return int(m.group(1))*60+int(m.group(2))
    return None


def get_buffer(t):
    return 45 if str(t).lower().startswith('aankomst') else 90


def conflict(t1, type1, t2, type2):
    return abs(t1-t2) < max(get_buffer(type1), get_buffer(type2))


def assign_buspalen(df):
    out=[]
    for d,g in df.sort_values(['datum','start']).groupby('datum'):
        stands={1:[],2:[],3:[],4:[]}
        for i,r in g.iterrows():
            if pd.isna(r['start']): out.append((i,None)); continue
            t=r['start']; typ=r['Vertrek /aankomst']
            placed=False
            for s in BUSPALEN:
                ok=True
                for tp, typ_prev in stands[s]:
                    if conflict(t, typ, tp, typ_prev): ok=False; break
                if ok:
                    stands[s].append((t,typ))
                    out.append((i,s)); placed=True; break
            if not placed: out.append((i,None))
    a=pd.DataFrame(out,columns=['idx','buspaal'])
    return df.merge(a,left_index=True,right_on='idx')


def apply_manual(df):
    df.loc[(df['datum']=='2026-07-10') & (df['Vakantieconcept']=='Crazy canyoning'),'buspaal']=1
    df.loc[(df['datum']=='2026-07-18') & (df['Vakantieconcept']=='Gardalicious'),'buspaal']=1
    df.loc[(df['datum']=='2026-08-21') & (df['Vakantieconcept']=='Double Fun Combi'),'buspaal']=2
    return df


def generate_pdf(df):
    styles=getSampleStyleSheet()
    bold=ParagraphStyle('b',parent=styles['Normal'],fontName='Helvetica-Bold')
    italic=ParagraphStyle('i',parent=styles['Normal'],fontName='Helvetica-Oblique')
    color_map={'1':colors.yellow,'2':colors.lightblue,'3':colors.red,'4':colors.purple}
    doc=SimpleDocTemplate(OUTPUT_FILE,pagesize=landscape(A4))
    el=[]
    for d,g in df.sort_values(['datum','start']).groupby('datum'):
        el.append(Paragraph(f"Datum: {d.strftime('%d-%m-%Y')}",styles['Heading1']))
        data=[["Tijd","Code","Vakantie","Centrum","Type","Buspaal","Andere"]]
        for _,r in g.iterrows():
            typ=str(r['Vertrek /aankomst'])
            style=italic if typ.lower().startswith('aankomst') else bold
            paal="" if pd.isna(r['buspaal']) else str(int(r['buspaal']))
            data.append([
                r['tijd'], str(r['Vakantiecode']),
                Paragraph(str(r['Vakantieconcept']),style),
                str(r.get('VakantieConcept Centrum','')),
                Paragraph(typ,style), paal,
                str(r.get('andere_opstapplaatsen',''))
            ])
        table=Table(data)
        ts=[('GRID',(0,0),(-1,-1),0.5,colors.black),('BACKGROUND',(0,0),(-1,0),colors.grey)]
        for i,row in enumerate(data[1:],start=1):
            if row[5] in color_map:
                ts.append(('BACKGROUND',(5,i),(5,i),color_map[row[5]]))
        table.setStyle(TableStyle(ts))
        el.append(table); el.append(PageBreak())
    doc.build(el)


def run():
    df=pd.read_excel(INPUT_FILE,engine='openpyxl')
    df['datum']=pd.to_datetime(df['datum'])
    df['tijd']=df['pakinguur'].apply(extract_time)
    df['start']=df['tijd'].apply(to_minutes)
    df=assign_buspalen(df)
    df=apply_manual(df)
    df.fillna('',inplace=True)
    generate_pdf(df)
    print("PDF gemaakt")

if __name__=='__main__': run()
