import openpyxl,json,re,sys,os,subprocess,urllib.request,urllib.parse,datetime as dt
PAGE='https://www.fa.ru/krasnodar/for-students/schedule/'
def get(u):
    return urllib.request.urlopen(urllib.request.Request(u,headers={'User-Agent':'Mozilla/5.0'}),timeout=60).read()
if len(sys.argv)>1: path=sys.argv[1]
else:
    links=re.findall(r'href="([^"]+/1-kurs-OFO[^"]+\.xlsx?)"',get(PAGE).decode('utf-8','ignore'))
    if not links: sys.exit('Файл 1 курса на странице не найден')
    open('k.xls','wb').write(get(urllib.parse.urljoin(PAGE,urllib.parse.quote(links[0],safe='/:%'))))
    subprocess.run(['soffice','--headless','--convert-to','xlsx','k.xls'],check=True);path='k.xlsx'
data={};dates=[]
clean=lambda v:' '.join(str(v).split()) if v not in (None,'') else ''
for s in openpyxl.load_workbook(path,data_only=True):
    g={}
    for m in s.merged_cells.ranges:
        for r in range(m.min_row,m.max_row+1):
            for c in range(m.min_col,m.max_col+1):g[r,c]=(m.min_row,m.min_col)
    val=lambda r,c:clean(s.cell(*g.get((r,c),(r,c))).value)
    h=next(r for r in range(1,30) if 'Группа' in val(r,4))
    aud=sorted({c for r in range(h-3,h) for c in range(1,s.max_column+1) if clean(s.cell(r,c).value).startswith('Ауд')})
    cols=[]
    for c in range(5,s.max_column+1):
        v=clean(s.cell(h,c).value)
        if v and any(a>c for a in aud): cols.append((c,v,min(a for a in aud if a>c)))
    names=[]
    for _,v,_ in cols:
        n=f"{s.title[3:]} · {v.replace('ГРУППА','Группа')}"
        k=sum(x.startswith(n) for x in names)
        names.append(n+f" (группа {k+1})" if k else n)
    for n in names:data[n]=[[] for _ in range(6)]
    day=-1;last=None
    for r in range(h+1,s.max_row+1):
        a=val(r,1)
        if re.match(r'\d\d\.\d\d\.\d{4}',a) and a!=last:
            day+=1;last=a
            if len(dates)<6 and a[:10] not in dates:dates.append(a[:10])
        t=val(r,4);num=val(r,2)
        if 0<=day<6 and num.isdigit() and re.match(r'\d',t) and clean(s.cell(r,4).value):
            for n,(c,_,ac) in zip(names,cols):
                if val(r,c):
                    who=val(r+1,c)
                    data[n][day].append([num,t,val(r,c),who if who!=val(r,c) else '',val(r,ac) or val(r+1,ac)])
me=next(n for n in data if n.startswith('Бизнес') and n.endswith('2'))
if not dates or not any(any(d) for d in data.values()): sys.exit('Пары не найдены, старое расписание оставлено')
store=json.load(open('data.json',encoding='utf-8')) if os.path.exists('data.json') else {}
first=dt.datetime.strptime(dates[0],'%d.%m.%Y')
first-=dt.timedelta(days=first.weekday())
for i in range(6):
    store[(first+dt.timedelta(i)).strftime('%d.%m.%Y')]={g:v[i] for g,v in data.items()}
json.dump(store,open('data.json','w',encoding='utf-8'),ensure_ascii=False)
print('Готово:',dates[0],len(data),'групп')
