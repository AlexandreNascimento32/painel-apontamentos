"""Lê a planilha de apontamentos (formato "Apontamentos_<Mês>_<Ano>.xlsm") e gera um JSON com
linhas, erros de apontamento, feriados e jornadas. Uso: python3 -I extrair.py planilha.xlsm saida.json"""
import openpyxl, json, re, sys, datetime, collections, warnings
warnings.filterwarnings('ignore')
P = sys.argv[1]
wv = openpyxl.load_workbook(P, data_only=True); wf = openpyxl.load_workbook(P)
NAMES = {'Cartucheira 1':'Cartucheira 1','Cartucheira 2':'Cartucheira 2','Dayuan':'Corte e Vinco Dayuan','Heidelberg ':'Corte e Vinco Heidelberg',
         'Suprema':'Corte e Vinco Suprema','Tiehu':'Corte e Vinco Thieu','750':'Ryobi 750','754':'Ryobi 754','622':'Ryobi 622'}
EQ2 = {'Cartucheira_1':'Cartucheira 1','Cartucheira_2':'Cartucheira 2','Corte e Vinco Thieu':'Corte e Vinco Thieu'}
def s(v): return re.sub(r'\s+',' ',str(v)).strip() if v not in (None,'') else ''
def pdt(v):
    v = s(v); m = re.match(r'(\d\d)/(\d\d)/(\d{4})-(\d\d):(\d\d)', v)
    return datetime.datetime(int(m[3]),int(m[2]),int(m[1]),int(m[4]),int(m[5])) if m else None
def num(v):
    try: return float(v)
    except Exception: return 0.0
def rec(vals, machine):
    ini = pdt(vals[8]); fim = pdt(vals[9])
    if not ini: return None
    h = round((fim-ini).total_seconds()/3600,4) if fim else num(vals[10])
    if h < 0: h += 24
    return dict(m=machine, lan=s(vals[1]), tipo=s(vals[3]) or '—', op=s(vals[4]) or 'Não identificado', os=s(vals[5]), cli=s(vals[6]),
                serv=s(vals[7]) if s(vals[7])!='0' else '', d=ini.strftime('%Y-%m-%d'), ini=ini.strftime('%H:%M'),
                fim=fim.strftime('%H:%M') if fim else '', h=round(h,3), q=int(num(vals[13])), mot=s(vals[20]) or '—')
rows=[]; errs=[]; caps={}
for sh, mname in NAMES.items():
    if sh not in wv.sheetnames: continue
    v = wv[sh]; f = wf[sh]
    caps[mname] = {'label':s(v['B4'].value),'val':v['B5'].value}
    if not caps[mname]['label']:
        for c in v[2]:
            if s(c.value)=='Capacidade': caps[mname]={'label':'Capacidade','val':v.cell(3,c.column).value}
    aj = v['G3'].value; aj = aj.strftime('%Y-%m-%d') if isinstance(aj, datetime.datetime) else None
    vrows = {r[0].row: [c.value for c in r] for r in v.iter_rows(min_row=8, max_row=min(v.max_row,1500))}
    for row in f.iter_rows(min_row=8, max_row=min(f.max_row,1500)):
        rn = row[0].row; vals = vrows.get(rn, [])
        if len(vals) < 21: continue
        r = rec(vals, mname)
        if not r: continue
        marks={}; com=[]; trat=[]
        for c in row[1:25]:
            rgb = c.fill.fgColor.rgb if c.fill.fill_type and isinstance(c.fill.fgColor.rgb,str) else None
            col = {'FFFFFF00':'Y','FFFF0000':'R','FFFFC000':'O'}.get(rgb)
            # comentário em célula sem cor = erro; em célula verde/azul = só observação
            if c.comment and not col and not c.fill.fill_type: col='Y'
            if col: marks[c.column_letter]=col
            if c.comment:
                ct = c.comment.text.strip()
                if ct.startswith('Alexandre:'): trat.append(re.sub(r'\s+',' ',ct[len('Alexandre:'):]).strip())
                else: com.append(re.sub(r'\s+',' ',ct.replace('Qualidade:','')).strip())
        red = sum(1 for x in marks.values() if x=='R')>=15 or s(vals[24] if len(vals)>24 else '')=='Apagar linha'
        criada = s(vals[1])=='Linha criada' or marks.get('B')=='Y' or (not s(vals[1]) and marks.get('I')=='Y' and marks.get('J')=='Y')
        fixed = s(vals[27]).lower() in ('sim','s','ok','x','ajustado','corrigido','feito') if len(vals)>27 else False
        e=[]
        if red: e.append(('Erro','Apontamento indevido (linha excluída)'))
        elif criada: e.append(('Erro','Apontamento não registrado (linha criada)'))
        else:
            for col,c in marks.items():
                if col=='E' and c=='Y': e.append(('Erro','Operador registrado errado'))
                elif col=='D' and c=='Y': e.append(('Erro','Tipo de apontamento errado'))
                elif col=='D' and c=='O': e.append(('Atenção','Parada fragmentada / tipo a revisar'))
                elif col=='U' and c=='Y': e.append(('Erro','Motivo de parada errado'))
                elif col=='U' and c=='O': e.append(('Atenção','Motivo a verificar'))
                elif col=='I' and c=='Y': e.append(('Erro','Horário de início errado'))
                elif col=='J' and c=='Y': e.append(('Erro','Horário de fim errado / não registrado'))
                elif col in 'IJ' and c=='O': e.append(('Atenção','Horário a verificar'))
                elif col=='N' and c=='Y': e.append(('Erro','Quantidade produzida errada'))
                elif col=='N' and c=='O': e.append(('Atenção','Quantidade a verificar'))
                elif col=='K' and c=='Y': e.append(('Erro','Tempo total errado'))
                elif col=='O' and c=='O': e.append(('Atenção','Produtividade fora do padrão'))
                elif col in 'LPR': e.append(('Atenção','Tempo/produtividade divergente'))
                elif col=='F' and c=='Y': e.append(('Erro','Nº OS errado'))
            seen=set(); e=[x for x in e if not (x in seen or seen.add(x))]
        r['excl']=red
        rows.append(r)
        for sev,t in e:
            errs.append(dict(m=mname,d=r['d'],op=r['op'],sev=sev,t=t,obs=' | '.join(dict.fromkeys(com)),trat=' | '.join(dict.fromkeys(trat)),
                             pend=not trat and not fixed and (aj is None or r['d']>aj),lan=r['lan'],ini=r['ini'],fim=r['fim'],mot=r['mot'],tipo=r['tipo']))
# demais máquinas (aba geral do mês, ex.: "Dez_01_a_18")
main = [n for n in wv.sheetnames if re.match(r'^[A-Za-zç]{3}_\d\d_a_\d\d', n)]
if main:
    v = wv[main[0]]
    for vals in v.iter_rows(min_row=2, values_only=True):
        if len(vals) < 21: continue
        eq = s(vals[2])
        if not eq: continue
        eq = EQ2.get(eq, eq)
        if eq in NAMES.values(): continue
        r = rec(vals, eq)
        if r: r['excl']=False; rows.append(r); caps.setdefault(eq, None)
ym = collections.Counter(r['d'][:7] for r in rows).most_common(1)[0][0]
hol=[]; holc=[]; jor={}
if 'Calendário' in wf.sheetnames:
    cw = wf['Calendário']
    for row in cw.iter_rows(min_row=4, max_row=9, max_col=7):
        for c in row:
            if isinstance(c.value,int) and c.fill.fill_type and c.fill.fgColor.rgb=='FFFFC000': hol.append('%s-%02d'%(ym,c.value))
            if isinstance(c.value,int) and c.fill.fill_type and c.fill.fgColor.rgb=='FFFFFF00': holc.append('%s-%02d'%(ym,c.value))
    for row in wv['Calendário'].iter_rows(min_row=3, values_only=True):
        if len(row)>9 and row[8] and row[9]: jor[EQ2.get(s(row[8]),s(row[8]))]=s(row[9])
json.dump(dict(ym=ym,rows=rows,errs=errs,caps=caps,hol=hol,holc=holc,jor=jor,audited=list(NAMES.values())),open(sys.argv[2],'w'),ensure_ascii=False)
pend=[e for e in errs if e['pend']]
print('mês',ym,'| linhas',len(rows),'| dias',len({r['d'] for r in rows}),'| último dia',max(r['d'] for r in rows))
print('erros pendentes',sum(1 for e in pend if e['sev']=='Erro'),'| atenção',sum(1 for e in pend if e['sev']!='Erro'),'| corrigidos',sum(1 for e in errs if not e['pend'] and e['sev']=='Erro'))
