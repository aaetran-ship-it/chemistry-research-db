"""Build data/*.xlsx and data/publications.csv from data/raw/."""
import json,os,sys,collections
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,HERE)
from members import M
import rules
DATA=os.path.join(HERE,'..','data')
CR=json.load(open(os.path.join(DATA,'crossref_dates.json')))
EF=os.path.join(DATA,'raw','extra.json'); EXTRA=json.load(open(EF)) if os.path.exists(EF) else []
FIRST,LAST=2007,rules.THIS_YEAR+1
rows=[];msum=[]
for emp,rank,name,ids,note in M:
    seen=set();ws=[]
    for aid in ids:
        f=os.path.join(DATA,'raw',f'{aid}.json')
        if os.path.exists(f):
            for w in json.load(open(f)):
                if w['id'] in seen: continue
                seen.add(w['id']);ws.append((aid,w))
    for w in EXTRA:  # confirmed papers that OpenAlex has not linked to the member's profile yet
        if name in w.get('_members',[]) and w['id'] not in seen: seen.add(w['id']);ws.append(('',w))
    for aid,w in ws:
        if not rules.counts(w): continue
        yr=rules.issue_year(w,CR)
        if not yr or yr<FIRST or yr>LAST: continue
        pl=w.get('primary_location') or {}; src=pl.get('source') or {}
        au=[a for a in w['authorships'] if aid and ((a.get('author') or {}).get('id') or '').endswith(aid)] or ([] if aid else [a for a in w['authorships'] if any('Najran' in (i.get('display_name') or '') for i in a.get('institutions',[]))])
        nj=any('Najran' in (i.get('display_name') or '') for a in au for i in a.get('institutions',[]))
        pos=au[0]['author_position'] if au else ''
        rows.append(dict(emp=emp,name=name,rank=rank,title=w['title'] or '',year=yr,journal=src.get('display_name') or '',
            issn_l=src.get('issn_l') or '',issn=';'.join(src.get('issn') or []),stype=src.get('type') or '',publisher=src.get('host_organization_name') or '',
            wtype=w['type'],cites=w['cited_by_count'],doi=(w.get('doi') or '').replace('https://doi.org/',''),nauth=len(w['authorships']),
            pos=pos,najran=nj,oa=w['id']))
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment
from openpyxl.utils import get_column_letter

QF=os.path.join(DATA,'quartiles.json'); Q=json.load(open(QF)) if os.path.exists(QF) else {}
QM=json.load(open(os.path.join(DATA,'quartiles_manual.json')))
for k,v in list(QM.items()):
    if isinstance(v,dict) and '_same_as' in v: QM[k]=QM[v['_same_as']]
def quart(r):
    ks=[r['issn_l']]+r['issn'].split(';')
    for k in ks:
        k=k.replace('-','').upper()
        if k in QM: return QM[k].get(str(r['year']),'')  # hand-checked yearly values
    return rules.quartile(ks,r['year'],Q)
for r in rows: r['q']=quart(r)
# Only papers in journals with a SCImago quartile count; the others are listed in their own sheet
UNR=[r for r in rows if r['q'] not in ('Q1','Q2','Q3','Q4')]
rows=[r for r in rows if r['q'] in ('Q1','Q2','Q3','Q4')]
wb=Workbook()
H=Font(bold=True,color='FFFFFF');F=PatternFill('solid',fgColor='1F4E78')
def sheet(ws,head,data,widths):
    ws.sheet_view.rightToLeft=True; ws.append(head)
    for c in ws[1]: c.font=H;c.fill=F;c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    for d in data: ws.append(d)
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
ws=wb.active; ws.title='الأبحاث'
TY={'article':'مقال','review':'مراجعة','book-chapter':'فصل كتاب','preprint':'مسودة أولية','letter':'رسالة','editorial':'افتتاحية','erratum':'تصحيح','book':'كتاب','other':'أخرى','paratext':'أخرى','dataset':'بيانات','dissertation':'رسالة علمية','report':'تقرير'}
data=[]
for r in sorted(rows,key=lambda r:(r['name'],-r['year'],-r['cites'])):
    data.append([r['emp'],r['name'],r['rank'],r['title'],r['year'],r['journal'],r['q'],r['cites'],TY.get(r['wtype'],r['wtype']),r['publisher'],r['issn_l'],r['nauth'],{'first':'أول','last':'أخير','middle':'وسط'}.get(r['pos'],''),'نعم' if r['najran'] else 'لا',('https://doi.org/'+r['doi']) if r['doi'] else '',r['oa']])
sheet(ws,['الرقم الوظيفي','اسم العضو','المرتبة','عنوان البحث','سنة النشر','المجلة / جهة النشر','تصنيف المجلة (SJR)','عدد الاقتباسات','نوع النشر','الناشر','ISSN','عدد المؤلفين','ترتيب العضو','بانتماء جامعة نجران','رابط DOI','معرّف OpenAlex'],data,[11,28,12,60,9,40,12,11,11,25,11,9,9,11,35,32])
# summary
ws2=wb.create_sheet('ملخص الأعضاء'); d2=[]
for emp,rank,name,ids,note in M:
    rs=[r for r in rows if r['name']==name]; c=sorted([r['cites'] for r in rs],reverse=True)
    h=sum(1 for i,x in enumerate(c) if x>=i+1)
    qc=collections.Counter(r['q'] for r in rs)
    d2.append([emp,name,rank,len(rs),sum(r['wtype'] in('article','review') for r in rs),sum(c),h,qc['Q1'],qc['Q2'],qc['Q3'],qc['Q4'],sum(r['pos']=='first' for r in rs),sum(r['najran'] for r in rs),max([r['year'] for r in rs],default=''),note or ('مطابق' if ids else '')])
sheet(ws2,['الرقم الوظيفي','اسم العضو','المرتبة','عدد المنشورات 2007–2027','مقالات ومراجعات','مجموع الاقتباسات','مؤشر h (للفترة)','Q1','Q2','Q3','Q4','باحث أول','بانتماء نجران','آخر سنة نشر','حالة المطابقة'],d2,[11,30,12,12,12,12,10,7,7,7,7,9,11,10,38])
# by year
ws3=wb.create_sheet('حسب السنة'); yrs=range(2007,2028); d3=[]
for emp,rank,name,ids,note in M:
    rs=[r for r in rows if r['name']==name]
    if rs: d3.append([name]+[sum(r['year']==y for r in rs) for y in yrs]+[len(rs)])
sheet(ws3,['اسم العضو']+[str(y) for y in yrs]+['المجموع'],d3,[30]+[7]*11+[9])
# journals
ws4=wb.create_sheet('المجلات'); J={}
for r in rows:
    k=r['issn_l'] or r['journal']
    if not r['journal']: continue
    j=J.setdefault(k,[r['journal'],r['issn_l'],r['publisher'],set(),0,set(),r['q']]); j[3].add(r['oa']); j[4]+=r['cites']; j[5].add(r['name'])
d4=sorted([[v[0],v[1],v[2],v[6],len(v[3]),v[4],len(v[5])] for v in J.values()],key=lambda x:-x[4])
sheet(ws4,['المجلة','ISSN','الناشر','التصنيف (آخر سنة)','عدد الأبحاث','مجموع الاقتباسات','عدد أعضاء القسم'],d4,[45,11,30,12,10,12,12])
PF=os.path.join(DATA,'patents.json'); P=json.load(open(PF)) if os.path.exists(PF) else []
PF0=os.path.join(DATA,'patents_pre2016.json'); P0=json.load(open(PF0)) if os.path.exists(PF0) else []
wsp=wb.create_sheet('براءات الاختراع',1)
sheet(wsp,['رقم البراءة','العنوان','أعضاء القسم المخترعون','الحالة','سنة الأولوية','المالك','ضمن فترة التقرير (2016–2026)','الرابط'],[[x['number'],x['title'],'، '.join(x['members']),x['status'],x['year'],x['assignee'],f,'https://patents.google.com/patent/'+x['number']] for L,f in ((P,'نعم'),(P0,'لا — قبل 2016')) for x in L],[18,60,50,12,11,30,18,45])
pc=collections.Counter(m for x in P for m in x['members'])
pc0=collections.Counter(m for x in P0 for m in x['members'])
for col,t in ((16,'براءات الاختراع 2016–2026'),(17,'براءات قبل 2016')):
    ws2.cell(1,col,t).font=H; ws2.cell(1,col).fill=F; ws2.column_dimensions[get_column_letter(col)].width=13
for i,row in enumerate(ws2.iter_rows(min_row=2),2):
    ws2.cell(i,16,pc.get(ws2.cell(i,2).value,0)); ws2.cell(i,17,pc0.get(ws2.cell(i,2).value,0))
ws5=wb.create_sheet('المنهجية'); ws5.sheet_view.rightToLeft=True
notes=['تُحتسب في كل الأوراق الأبحاث المنشورة في مجلات مصنفة Q1–Q4 في SCImago فقط. الأبحاث غير المصنفة (مجلات خرجت من Scopus، كتب، مؤتمرات، مجلات غير مفهرسة) في ورقة «غير المصنفة» ولا تدخل في الأعداد.',
'ورقة «التحكيم» من قسم Peer review في سجل ORCID العام لكل عضو (27/12/2026). عدم ظهور عضو لا يعني أنه لم يحكّم.','مصدر الأبحاث والاقتباسات: قاعدة OpenAlex المفتوحة (تاريخ الاستخراج '+__import__('datetime').date.today().isoformat()+')، لأن Google Scholar لا يسمح بالاستخراج الآلي ويطلب تسجيل الدخول.',
'أرقام الاقتباسات في OpenAlex أقل عادة من Google Scholar لأن Scholar يحتسب مصادر غير محكّمة أيضًا.',
'الفترة: 2007–2026، وتشمل كل منشورات العضو في الفترة ولو كانت قبل انضمامه للجامعة (عمود "بانتماء جامعة نجران" يميّز ذلك). تظهر أيضًا أبحاث وُضعت فعلًا في أعداد 2027.',
'سنة البحث: سنة عدد المجلة الذي نُشر فيه من Crossref (تاريخ الطبعة أو العدد)، كما يفعل Google Scholar. البحث المنشور إلكترونيًا في 2025 ضمن عدد 2026 يُحتسب في 2026. البحث الذي لم يُوضع في عدد بعد يُحتسب بسنة نشره الإلكتروني ولا يتجاوز السنة الحالية.',
'ما يُحتسب: المقالات والمراجعات وأوراق المؤتمرات والفصول والكتب والرسائل. لا تُحتسب ردود المؤلفين على المحكمين، ولا المسودات قبل النشر (Research Square وSSRN)، ولا إشعارات سحب الأبحاث، ولا التصحيحات، ولا ملفات البنى البلورية (CCDC).',
'أُضيف بحثان مؤكدان في Microchemical Journal 2025 لم يربطهما OpenAlex بملفات أصحابهما بعد: 10.1016/j.microc.2025.115345 و10.1016/j.microc.2025.115297.',
'التصنيف Q1–Q4 من SCImago (SJR Best Quartile: أفضل ربع للمجلة عبر تخصصاتها) لسنة نشر البحث. الملف السنوي المتاح حاليًا هو 2025، فيُستخدم لكل السنوات. المجلة التي خرجت من Scopus لا تُصنف بعد آخر سنة لها. Arabian Journal of Chemistry مصنفة بقيمها السنوية من صفحتها في SCImago: Q2 في 2017–2018 وQ1 في 2019–2024، وبحث 2025 فيها بلا تصنيف لخروجها من Scopus بعد 2024. المجلات غير المفهرسة في Scopus تظهر بلا تصنيف.' if Q else 'عمود التصنيف Q1–Q4 فارغ حاليًا بانتظار ملف SCImago.',
'البحث المشترك بين أكثر من عضو يظهر مرة لكل عضو في ورقة الأبحاث.',
'براءات الاختراع من Google Patents (يشمل المكاتب الأمريكية والكورية والأوروبية وWIPO وغيرها، بالأسماء اللاتينية والكورية): البراءات بأولوية 2016–2026 تدخل في الإحصاءات، والأقدم مذكورة بعلامة «قبل 2016».',
'المطابقة بين الأسماء العربية والملفات البحثية تمت يدويًا؛ الحالات المرجّحة مذكورة في عمود "حالة المطابقة". 12 عضوًا (معظمهم معيدون ومحاضرون مبتعثون) لم يُعثر لهم على منشورات.']
for n in notes: ws5.append([n])
ws5.column_dimensions['A'].width=130
for row in ws5.iter_rows():
    for c in row: c.alignment=Alignment(wrap_text=True)
wsu=wb.create_sheet('غير المصنفة (غير محتسبة)')
sheet(wsu,['الرقم الوظيفي','اسم العضو','عنوان البحث','سنة النشر','المجلة / جهة النشر','نوع النشر','الاقتباسات','رابط DOI'],
      [[r['emp'],r['name'],r['title'],r['year'],r['journal'],TY.get(r['wtype'],r['wtype']),r['cites'],('https://doi.org/'+r['doi']) if r['doi'] else ''] for r in sorted(UNR,key=lambda r:(r['name'],r['journal'],r['year']))],[11,28,60,9,40,11,10,35])
PR=json.load(open(os.path.join(DATA,'peer_reviews.json')))
wsr=wb.create_sheet('التحكيم (Peer Review)')
sheet(wsr,['اسم العضو','ORCID','المجلة','عدد المراجعات','السنوات','المصدر'],
      [[r['name'],r['orcid'],j['j'],j['n'],str(j['y1']) if j['y1']==j['y2'] else f"{j['y1']}–{j['y2']}",j.get('src') or 'سجل ORCID العام: https://orcid.org/'+r['orcid']] for r in PR for j in r['journals']],[28,22,50,12,12,50])
wb.save(os.path.join(DATA,'قاعدة_أبحاث_قسم_الكيمياء.xlsx'))
import csv
with open(os.path.join(DATA,'publications.csv'),'w',newline='',encoding='utf-8-sig') as f:
    w=csv.writer(f); w.writerow([c.value for c in ws[1]]); w.writerows(data)
print('ok',len(data),'with q',sum(1 for r in rows if r['q']))
