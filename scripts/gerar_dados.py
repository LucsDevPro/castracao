"""Lê a planilha mais recente de planilha/ e gera data.json (sem CPF e endereço)."""
import glob, json, os, re, subprocess
import pandas as pd

def recente(arqs):
    def t(a):
        try: return int(subprocess.check_output(['git','log','-1','--format=%ct','--',a],text=True).strip() or 0)
        except Exception: return 0
    return max(arqs, key=lambda a: (t(a), os.path.getmtime(a)))

def baixar(fid):
    import urllib.request
    for u in (f'https://drive.google.com/uc?export=download&id={fid}', f'https://docs.google.com/spreadsheets/d/{fid}/export?format=xlsx'):
        try:
            b = urllib.request.urlopen(urllib.request.Request(u, headers={'User-Agent':'Mozilla/5.0'}), timeout=60).read()
            if b[:2] == b'PK' or b[:4] == b'\xd0\xcf\x11\xe0':
                open('/tmp/planilha.xls','wb').write(b); return '/tmp/planilha.xls'
        except Exception as e: print('falha em', u.split('?')[0], e)
    raise SystemExit('Não foi possível baixar a planilha do Drive. Confira se o compartilhamento está como "Qualquer pessoa com o link" e se PLANILHA_ID está correto.')

if os.environ.get('PLANILHA_ID'): arq = baixar(os.environ['PLANILHA_ID'])
else:
    arqs = [a for a in glob.glob('planilha/*') if a.lower().endswith(('.xls','.xlsx'))]
    if not arqs: raise SystemExit('Defina o segredo PLANILHA_ID ou coloque a planilha em planilha/')
    arq = recente(arqs)
try: df = pd.read_excel(arq, header=None, engine='openpyxl')
except Exception: df = pd.read_excel(arq, header=None, engine='xlrd')

s = lambda v: '' if pd.isna(v) else re.sub(r'\s+', ' ', str(v)).strip()
hdr = next(i for i in range(len(df)) if any(s(v).upper().startswith('ANIMAL') for v in df.iloc[i]) and any(s(v).upper().startswith('SUBMETIDO') for v in df.iloc[i]))
col = {}
for j, v in enumerate(df.iloc[hdr]):
    v = s(v).upper()
    for k in ['RESPONSÁVEL','ANIMAL','ESPÉCIE','IDENTIFICAÇÃO','SUBMETIDO','DATA','LOCAL DA CIRURGIA','TIPO DA INTERCORRÊNCIA','CONSIDERAÇÕES','DESCRIÇÃO DA INTERCORRÊNCIA','HOUVE ÓBITO']:
        if v.startswith(k) and k not in col: col[k] = j

imp = re.findall(r'Impresso por .*?(\d{2}/\d{2}/\d{4} \d{2}:\d{2})', ' '.join(s(x) for x in df.values.ravel()))
rows, nao = [], 0
for i in range(hdr+1, len(df)):
    r = df.iloc[i]; sub = s(r[col['SUBMETIDO']]).upper()
    if not s(r[col['ANIMAL']]) or sub not in ('SIM','NÃO','NAO'): continue
    if sub != 'SIM': nao += 1; continue
    esp = {'Gato':'Felina','Cão':'Canina'}.get(s(r[col['ESPÉCIE']]), s(r[col['ESPÉCIE']]))
    d = s(r[col['DATA']])
    iso = '-'.join(reversed(d.split('/'))) if re.fullmatch(r'\d{2}/\d{2}/\d{4}', d) else (d[:10] if re.match(r'\d{4}-\d{2}-\d{2}', d) else '')
    nota = ' '.join(x for x in [s(r[col['TIPO DA INTERCORRÊNCIA']]), s(r[col['CONSIDERAÇÕES']]), s(r[col['DESCRIÇÃO DA INTERCORRÊNCIA']])] if x)
    rows.append(dict(a=s(r[col['ANIMAL']]), t=s(r[col['RESPONSÁVEL']]) if 'RESPONSÁVEL' in col else '', e=esp, c=s(r[col['IDENTIFICAÇÃO']]), d=iso, n=nota, ob=s(r[col['HOUVE ÓBITO']]).upper()=='SIM'))

rows = sorted([x for x in rows if x['d']], key=lambda x: x['a'].lower())
rows.sort(key=lambda x: x['d'], reverse=True)
out = dict(meta=dict(castrados=len(rows), nao_castrados=nao, impresso=imp[-1] if imp else ''), rows=rows)
json.dump(out, open('data.json','w',encoding='utf-8'), ensure_ascii=False, separators=(',',':'))
print(arq, len(rows), nao)
