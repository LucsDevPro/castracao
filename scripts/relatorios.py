"""Gera relatorio/relatorio-castracoes-uvz.xlsx e .pdf a partir dos dados já anonimizados (sem CPF e endereço)."""
import os, re, datetime as dt
from collections import Counter, defaultdict

MES = ['jan','fev','mar','abr','mai','jun','jul','ago','set','out','nov','dez']
DIA = ['Seg','Ter','Qua','Qui','Sex','Sáb','Dom']
def tc(s):
    s = re.sub(r'(^|\s)(\S)', lambda m: m.group(1)+m.group(2).upper(), (s or '').lower())
    return re.sub(r'\s(De|Da|Do|Das|Dos|E)(?=\s)', lambda m: m.group(0).lower(), s)
def dd(iso): return dt.date.fromisoformat(iso)
def br(d): return d.strftime('%d/%m/%Y')
def seg(d): return d - dt.timedelta(days=d.weekday())

def agregar(out):
    R = out['rows']; T = out['meta']
    ds = sorted(dd(x['d']) for x in R)
    A = dict(n=len(R), ini=ds[0], fim=ds[-1], imp=T.get('impresso',''))
    A['esp'] = Counter(x['e'] or 'Não informado' for x in R)
    A['dias'] = len(set(x['d'] for x in R))
    A['mes'] = sorted(Counter(x['d'][:7] for x in R).items())
    A['sem_dia'] = Counter(dd(x['d']).weekday() for x in R)
    sem = defaultdict(lambda: [0]*7)
    for x in R: d = dd(x['d']); sem[seg(d)][d.weekday()] += 1
    w, a = [], seg(A['ini'])
    while a <= seg(A['fim']): w.append((a, sem[a] if a in sem else [0]*7)); a += dt.timedelta(days=7)
    A['sem'] = w
    g = defaultdict(list)
    for x in R: g[x['k'] or 'n:'+x['t']].append(x)
    T2 = []
    for v in g.values():
        nome = Counter(x['t'] for x in v).most_common(1)[0][0]
        e = Counter(x['e'] for x in v)
        T2.append(dict(nome=tc(nome), n=len(v), c=e['Canina'], g=e['Felina'], p=min(x['d'] for x in v), u=max(x['d'] for x in v), an=', '.join(tc(x['a']) for x in sorted(v, key=lambda y: y['d']))))
    A['tut_total'] = len(T2)
    A['tut'] = sorted([t for t in T2 if t['n'] >= 2], key=lambda t: (-t['n'], t['nome']))
    A['oc'] = sorted([x for x in R if x['n'] or x['ob']], key=lambda x: x['d'], reverse=True)
    A['ob'] = sum(1 for x in R if x['ob'])
    return A

def pendencias(R):
    c = Counter(x['c'] for x in R if x['c']); d = Counter((x['a'].lower(), x['k'] or x['t'], x['d']) for x in R); L = []
    for x in R:
        if not x['c']: L.append(('Sem identificação (microchip)', x))
        elif not re.fullmatch(r'\d{15}', x['c']): L.append(('Identificação fora do padrão de 15 dígitos', x))
        if x['c'] and c[x['c']] > 1: L.append(('Identificação repetida em mais de um animal', x))
        if not x['e']: L.append(('Espécie não informada', x))
        if not x['t']: L.append(('Tutor não informado', x))
        if x['ob'] and not x['n']: L.append(('Óbito sem descrição', x))
        if d[(x['a'].lower(), x['k'] or x['t'], x['d'])] > 1: L.append(('Possível registro duplicado (mesmo animal, tutor e data)', x))
    return sorted(L, key=lambda p: (p[0], -dd(p[1]['d']).toordinal()))

def xlsx(A, R, path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb = Workbook(); H = PatternFill('solid', fgColor='002B68'); HF = Font(bold=True, color='FFFFFF')
    def folha(nome, cab, linhas, larg, datas=()):
        ws = wb.create_sheet(nome); ws.append(cab)
        for c in ws[1]: c.fill = H; c.font = HF; c.alignment = Alignment(vertical='center', wrap_text=True)
        for l in linhas: ws.append(l)
        for i, wd in enumerate(larg, 1): ws.column_dimensions[get_column_letter(i)].width = wd
        for i in datas:
            for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                for c in row: c.number_format = 'DD/MM/YYYY'
        ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
        return ws
    ws = wb.active; ws.title = 'Resumo'
    ws['A1'] = 'Relatório de Castrações · UVZ – Unidade de Vigilância em Zoonoses'; ws['A1'].font = Font(bold=True, size=14, color='002B68')
    ws['A2'] = 'Prefeitura Municipal de Ponta Porã'
    ws['A3'] = f'Período: {br(A["ini"])} a {br(A["fim"])}' + (f' · relatório impresso em {A["imp"]}' if A['imp'] else '')
    L = [('Animais castrados', A['n']), ('Cães', A['esp']['Canina']), ('Gatos', A['esp']['Felina']), ('Dias de cirurgia', A['dias']),
         ('Média por dia de cirurgia', round(A['n']/A['dias'], 1)), ('Tutores atendidos', A['tut_total']), ('Tutores com 2 ou mais animais', len(A['tut'])),
         ('Animais desses tutores', sum(t['n'] for t in A['tut'])), ('Animais com ocorrência', len(A['oc'])), ('Óbitos', A['ob'])]
    for i, (k, v) in enumerate(L, 5):
        ws.cell(i, 1, k).font = Font(bold=True); ws.cell(i, 2, v)
    ws.column_dimensions['A'].width = 38; ws.column_dimensions['B'].width = 14
    folha('Por mês', ['Mês', 'Castrações', '% do total'], [[f'{MES[int(m[5:])-1]}/{m[:4]}', n, round(n/A['n'], 3)] for m, n in A['mes']], [14, 12, 12])
    for r in wb['Por mês'].iter_rows(min_row=2, min_col=3, max_col=3):
        r[0].number_format = '0.0%'
    folha('Por semana', ['Semana (início)'] + DIA + ['Total'], [[a, *c, sum(c)] for a, c in A['sem']], [16]+[7]*7+[9], datas=(1,))
    folha('Dia da semana', ['Dia', 'Castrações'], [[DIA[i], A['sem_dia'][i]] for i in range(7)], [12, 12])
    folha('Tutores 2+ animais', ['Tutor', 'Animais', 'Cães', 'Gatos', 'Primeira castração', 'Última castração', 'Animais'],
          [[t['nome'], t['n'], t['c'], t['g'], dd(t['p']), dd(t['u']), t['an']] for t in A['tut']], [38, 9, 7, 7, 18, 18, 90], datas=(5, 6))
    folha('Ocorrências e óbitos', ['Data', 'Animal', 'Tutor', 'Espécie', 'Óbito', 'Descrição'],
          [[dd(x['d']), tc(x['a']), tc(x['t']), x['e'], 'Sim' if x['ob'] else 'Não', x['n']] for x in A['oc']], [14, 18, 34, 10, 8, 80], datas=(1,))
    folha('Animais', ['Animal', 'Tutor', 'Espécie', 'Identificação', 'Data', 'Ocorrência'],
          [[tc(x['a']), tc(x['t']), x['e'] or 'Não informado', x['c'], dd(x['d']), 'Óbito' if x['ob'] else ('Registrada' if x['n'] else '')] for x in R], [20, 36, 14, 20, 14, 14], datas=(5,))
    folha('Pendências', ['Pendência', 'Animal', 'Tutor', 'Espécie', 'Identificação', 'Data'], [[k, tc(x['a']), tc(x['t']), x['e'] or 'Não informada', x['c'], dd(x['d'])] for k, x in pendencias(R)], [48, 20, 36, 14, 20, 14], datas=(6,))
    wb.save(path)

def pdf(A, R, path, logo):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.units import mm
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether
    from reportlab.graphics.shapes import Drawing
    from reportlab.graphics.charts.barcharts import VerticalBarChart
    NV, BL = colors.HexColor('#002B68'), colors.HexColor('#0086CE')
    st = lambda n, **k: ParagraphStyle(n, fontName=k.pop('f', 'Helvetica'), **k)
    h1 = st('h1', f='Helvetica-Bold', fontSize=18, textColor=NV, leading=22); h2 = st('h2', f='Helvetica-Bold', fontSize=12, textColor=NV, spaceBefore=14, spaceAfter=6)
    p = st('p', fontSize=9, leading=12, textColor=colors.HexColor('#33415c')); sm = st('sm', fontSize=7.5, leading=9)
    def tab(dados, larg, cab=True, fs=8.5, zebra=True):
        t = Table(dados, colWidths=larg, repeatRows=1 if cab else 0)
        s = [('FONTSIZE', (0,0), (-1,-1), fs), ('VALIGN', (0,0), (-1,-1), 'MIDDLE'), ('LINEBELOW', (0,0), (-1,-1), .25, colors.HexColor('#d5dde9')), ('TOPPADDING', (0,0), (-1,-1), 3), ('BOTTOMPADDING', (0,0), (-1,-1), 3)]
        if cab: s += [('BACKGROUND', (0,0), (-1,0), NV), ('TEXTCOLOR', (0,0), (-1,0), colors.white), ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold')]
        if zebra: s += [('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor('#f2f6fb')])]
        t.setStyle(TableStyle(s)); return t
    def graf(rot, val, w=170*mm, h=48*mm):
        d = Drawing(w, h); c = VerticalBarChart(); c.x, c.y, c.width, c.height = 22, 18, w-30, h-28
        c.data = [val]; c.categoryAxis.categoryNames = rot; c.bars[0].fillColor = BL; c.bars.strokeColor = None
        c.valueAxis.valueMin = 0; c.valueAxis.visibleGrid = True; c.valueAxis.gridStrokeColor = colors.HexColor('#e1e8f2')
        c.categoryAxis.labels.fontSize = 6.5; c.valueAxis.labels.fontSize = 7; c.barLabelFormat = '%d'; c.barLabels.fontSize = 6.5; c.barLabels.nudge = 5
        c.categoryAxis.labels.angle = 0 if len(rot) < 12 else 45; c.categoryAxis.labels.dy = -2 if len(rot) < 12 else -8; c.categoryAxis.labels.boxAnchor = 'n' if len(rot) < 12 else 'ne'
        d.add(c); return d
    def pag(c, doc):
        c.saveState(); W, H = A4
        if os.path.exists(logo): c.drawImage(logo, 18*mm, H-22*mm, width=38*mm, height=38*mm*110/291, mask='auto')
        c.setFont('Helvetica', 7.5); c.setFillColor(colors.HexColor('#5d6f94'))
        c.drawRightString(W-18*mm, H-15*mm, 'UVZ · Unidade de Vigilância em Zoonoses'); c.drawRightString(W-18*mm, H-19*mm, 'Prefeitura Municipal de Ponta Porã')
        c.setStrokeColor(colors.HexColor('#f5b400')); c.setLineWidth(1.6); c.line(18*mm, H-24*mm, W-18*mm, H-24*mm)
        c.drawString(18*mm, 10*mm, 'Dados sem CPF e endereço'); c.drawRightString(W-18*mm, 10*mm, f'Página {doc.page}'); c.restoreState()
    n = A['n']; E = []
    E += [Spacer(1, 4*mm), Paragraph('Relatório de Castrações', h1), Paragraph(f'Período: {br(A["ini"])} a {br(A["fim"])}' + (f' · relatório impresso em {A["imp"]}' if A['imp'] else ''), p), Spacer(1, 6)]
    k = [('Castrados', n), ('Cães', A['esp']['Canina']), ('Gatos', A['esp']['Felina']), ('Média/dia', str(round(n/A['dias'], 1)).replace('.', ',')), ('Ocorrências', len(A['oc'])), ('Óbitos', A['ob'])]
    kt = Table([[str(v) for _, v in k], [t for t, _ in k]], colWidths=[28*mm]*6, rowHeights=[28, 16]); kt.setStyle(TableStyle([('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'), ('FONTSIZE', (0,0), (-1,0), 18), ('TEXTCOLOR', (0,0), (-1,0), NV), ('FONTSIZE', (0,1), (-1,1), 7.5), ('TEXTCOLOR', (0,1), (-1,1), colors.HexColor('#5d6f94')), ('ALIGN', (0,0), (-1,-1), 'CENTER'), ('BOX', (0,0), (-1,-1), .5, colors.HexColor('#d5dde9')), ('INNERGRID', (0,0), (-1,-1), .25, colors.HexColor('#e1e8f2')), ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#f7faff')), ('TOPPADDING', (0,0), (-1,-1), 6)]))
    E += [kt, Paragraph('Castrações por mês', h2), graf([f'{MES[int(m[5:])-1]}/{m[2:4]}' for m, _ in A['mes']], [v for _, v in A['mes']])]
    E += [tab([['Mês', 'Castrações', '% do total']] + [[f'{MES[int(m[5:])-1]}/{m[:4]}', v, f'{v/n*100:.1f}%'.replace('.', ',')] for m, v in A['mes']], [40*mm, 35*mm, 35*mm])]
    E += [Paragraph('Castrações por semana', h2), graf([a.strftime('%d/%m') for a, _ in A['sem']], [sum(c) for _, c in A['sem']])]
    pc_ = lambda v: f'{v/n*100:.1f}%'.replace('.', ',')
    te = tab([['Espécie', 'Animais', '%']] + [[('Cães' if e == 'Canina' else 'Gatos' if e == 'Felina' else e), v, pc_(v)] for e, v in A['esp'].most_common()], [32*mm, 24*mm, 22*mm])
    td = tab([['Dia da semana', 'Castrações', '%']] + [[DIA[i], A['sem_dia'][i], pc_(A['sem_dia'][i])] for i in range(7)], [32*mm, 24*mm, 22*mm])
    ot = Table([[te, td]], colWidths=[88*mm, 88*mm]); ot.setStyle(TableStyle([('VALIGN', (0,0), (-1,-1), 'TOP'), ('LEFTPADDING', (0,0), (-1,-1), 0)]))
    E += [Paragraph('Distribuição por espécie e dia da semana', h2), ot]
    E += [Paragraph(f'Tutores com 2 ou mais animais ({len(A["tut"])} de {A["tut_total"]} tutores · {sum(t["n"] for t in A["tut"])} animais)', h2),
          tab([['Tutor', 'Animais', 'Cães', 'Gatos', 'Primeira', 'Última']] + [[Paragraph(t['nome'], sm), t['n'], t['c'], t['g'], br(dd(t['p'])), br(dd(t['u']))] for t in A['tut'][:15]], [78*mm, 18*mm, 15*mm, 15*mm, 22*mm, 22*mm]),
          Paragraph('Lista completa dos tutores na planilha Excel.', sm)]
    E += [Paragraph(f'Intercorrências e óbitos ({len(A["oc"])} registros)', h2),
          tab([['Data', 'Animal', 'Tutor', 'Descrição']] + [[br(dd(x['d'])), Paragraph(tc(x['a']) + (' (óbito)' if x['ob'] else ''), sm), Paragraph(tc(x['t']), sm), Paragraph(x['n'] or 'Sem descrição na planilha', sm)] for x in A['oc']], [20*mm, 32*mm, 50*mm, 68*mm])]
    E += [PageBreak(), Paragraph('Anexo · Relação de animais castrados', h2),
          tab([['Animal', 'Tutor', 'Espécie', 'Identificação', 'Data']] + [[Paragraph(tc(x['a']), sm), Paragraph(tc(x['t']), sm), (x['e'] or '—'), x['c'] or '—', br(dd(x['d']))] for x in R], [30*mm, 58*mm, 18*mm, 40*mm, 24*mm], fs=7.5)]
    SimpleDocTemplate(path, pagesize=A4, leftMargin=18*mm, rightMargin=18*mm, topMargin=30*mm, bottomMargin=16*mm, title='Relatório de Castrações · UVZ Ponta Porã', author='UVZ · Prefeitura Municipal de Ponta Porã').build(E, onFirstPage=pag, onLaterPages=pag)

def gerar(out, pasta='relatorio'):
    os.makedirs(pasta, exist_ok=True); A = agregar(out); R = out['rows']
    xlsx(A, R, f'{pasta}/relatorio-castracoes-uvz.xlsx'); pdf(A, R, f'{pasta}/relatorio-castracoes-uvz.pdf', 'logo.png')
