"""Coloca o JSON gerado por extrair.py dentro do index.html (bloco <script id="dados">).
Uso: python3 -I atualizar.py dados.json index.html [nome_da_planilha]"""
import json, re, sys, collections
RAW, HTML = sys.argv[1], sys.argv[2]
FONTE = sys.argv[3] if len(sys.argv)>3 else None
MESES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro']
t = open(HTML, encoding='utf-8').read()
m = re.search(r'(<script type="application/json" id="dados">)(.*?)(</script>)', t, flags=re.S)
A = json.loads(m.group(2).replace('<\\/','</'))
dez = json.load(open(RAW, encoding='utf-8'))
ym = dez['ym']; ano, mes = ym.split('-')
base = A['months'].get(ym) or A['months'][A['order'][-1]]
ref = A['months']['2026-11']  # parâmetros das máquinas (aba Parâmetros de novembro)
NORM = {'setup (acerto)':'Setup','falta de mp':'Falta de Matéria Prima','sem trabalho/ocioso':'Sem Trabalho/Ocioso',
        'operador em outro equipamento':'Operador em Outro Equipamento','sem serviço':'Sem Serviço'}
for r in dez['rows']:
    mo = r['mot']
    if mo == '—': mo = 'Não informado'
    mo = NORM.get(mo.lower(), mo)
    if mo.lower() == 'setup': mo = 'Setup'
    r['mot'] = mo
    if r['tipo'] == '—': r['tipo'] = 'Produção' if mo=='Produção' else ('Acerto' if mo=='Setup' else 'Ocioso')
    for k in ['row','os','ajust']: r.pop(k, None)
    r['serv'] = r['serv'][:60]; r['cli'] = r.get('cli','')[:40]; r['obs'] = ''
errs = [dict(e) for e in dez['errs'] if e['pend']]
for e in errs: e.pop('pend', None)
P = set(ref['params'])
last = max(r['d'] for r in dez['rows'] if r['m'] in P)
nome = MESES[int(mes)-1]
fonte = FONTE or f'Apontamentos_{nome}_{ano}'
d2 = dict(base)
d2.update(ym=ym, nome=nome, rows=dez['rows'], errs=errs,
          caps={mm: ({'label':'Capacidade','val':ref['params'][mm]['cap']} if mm in ref['params'] else None) for mm in set(r['m'] for r in dez['rows'])},
          hol=dez['hol'], holc=dez['holc'], jor=dez['jor'] or base.get('jor', {}), audited=dez['audited'],
          src=f'planilha {fonte} · dados de 01 a {last[8:]}/{mes}')
antes = A['months'].get(ym)
A['months'][ym] = d2
if ym not in A['order']: A['order'] = sorted(A['order'] + [ym])
js = json.dumps(A, ensure_ascii=False, separators=(',',':')).replace('</','<\\/')
t = t[:m.start(2)] + js + t[m.end(2):]
open(HTML, 'w', encoding='utf-8').write(t)
mudou = antes is None or antes.get('rows') != d2['rows'] or antes.get('errs') != d2['errs']
print(f'{nome}/{ano}: {len(d2["rows"])} linhas, até {last[8:]}/{mes}, {sum(1 for e in errs if e["sev"]=="Erro")} erros em aberto' + ('' if mudou else ' (sem mudanças nos dados)'))
print('erros por máquina', collections.Counter(e['m'] for e in errs if e['sev']=='Erro').most_common())
print('erros por operador', collections.Counter(e['op'] for e in errs if e['sev']=='Erro').most_common(6))
