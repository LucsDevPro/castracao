"""Lê a planilha mais recente de planilha/ e gera data.json (sem CPF, endereço ou nome do responsável)."""
import glob, json, os, re, subprocess
import pandas as pd

def recente(arqs):
    def t(a):
        try: return int(subprocess.check_output(['git','log','-1','--format=%ct','--',a],text=True).strip() or 0)
        except Exception: return 0
    return max(arqs, key=lambda a: (t(a), os.path.getmtime(a)))

arqs = [a for a in glob.glob('planilha/*') if a.lower().endswith(('.xls','.xlsx'))]
if not arqs: raise SystemExit('Nenhuma planilha em planilha/')
arq = recente(arqs)
try: df = pd.read_excel(arq, header=None, engine='openpyxl')
except Exception: df = pd.read_excel(arq, header=None, engine='xlrd')

s = lambda v: '' if pd.isna(v) else re.sub(r'\s+', ' ', str(v)).strip()
hdr = next(i for i in range(len(df)) if s(df.iat[i,0]).upper() == 'RESPONSÁVEL')
col = {}
for j, v in enumerate(df.iloc[hdr]):
    v = s(v).upper()
    for k in ['ANIMAL','ESPÉCIE','IDENTIFICAÇÃO','SUBMETIDO','DATA','LOCAL DA CIRURGIA','TIPO DA INTERCORRÊNCIA','CONSIDERAÇÕES','DESCRIÇÃO DA INTERCORRÊNCIA','HOUVE ÓBITO']:
        if v.startswith(k) and k not in col: col[k] = j

txt = ' '.join(s(x) for x in df.iloc[:hdr+1].values.ravel() if s(x))
imp = re.findall(r'Impresso por .*?(\d{2}/\d{2}/\d{4} \d{2}:\d{2})', ' '.join(s(x) for x in df[0].tolist()))
rows, nao = [], 0
for i in range(hdr+1, len(df)):
    r = df.iloc[i]; sub = s(r[col['SUBMETIDO']]).upper()
    if not s(r[col['ANIMAL']]) or sub not in ('SIM','NÃO','NAO'): continue
    if sub != 'SIM': nao += 1; continue
    esp = {'Gato':'Felina','Cão':'Canina'}.get(s(r[col['ESPÉCIE']]), s(r[col['ESPÉCIE']]))
    d = s(r[col['DATA']])
    iso = '-'.join(reversed(d.split('/'))) if re.fullmatch(r'\d{2}/\d{2}/\d{4}', d) else ''
    nota = ' '.join(x for x in [s(r[col['TIPO DA INTERCORRÊNCIA']]), s(r[col['CONSIDERAÇÕES']]), s(r[col['DESCRIÇÃO DA INTERCORRÊNCIA']])] if x)
    rows.append(dict(a=s(r[col['ANIMAL']]), e=esp, c=s(r[col['IDENTIFICAÇÃO']]), d=iso, l=s(r[col['LOCAL DA CIRURGIA']]), n=nota, ob=s(r[col['HOUVE ÓBITO']]).upper()=='SIM'))

rows = [x for x in rows if x['d']]
out = dict(meta=dict(castrados=len(rows), nao_castrados=nao, impresso=imp[-1] if imp else ''), rows=rows)
json.dump(out, open('data.json','w',encoding='utf-8'), ensure_ascii=False, separators=(',',':'))
print(arq, len(rows), nao)
