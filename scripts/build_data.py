"""Junta os Excel 'Recebimentos Selectivos' do Martin Müller (IEL) numa só tabela mensal.
Fonte de 2024 e 2025: 20260131 (tem os dois anos completos).
Fonte de 2026: 20261130 (cumulativo; os meses anteriores não mudaram entre versões), mas as
folhas e transferências de 2026 vêm do Mapa de Tesouraria de novembro (registo contabilístico):
o Excel do Martin repete em maio as transferências de abril e difere 10,20 € em março."""
import openpyxl, json, sys, os

SRC = sys.argv[1]
MES = ['JAN','FEV','MAR','ABR','MAI','JUN','JUL','AGO','SET','OUT','NOV','DEZ']

def blocks(path):
    ws = openpyxl.load_workbook(path, data_only=True)['Tabelle1']
    d, blk = {}, None
    for r in ws.iter_rows(values_only=True):
        if r[0] in (2024, 2025, 2026):
            blk = r[0]; continue
        if isinstance(r[0], str) and blk:
            d.setdefault(blk, {})[r[0].strip()] = [x if isinstance(x, (int, float)) else None for x in r[1:13]]
    return d

jan = blocks(os.path.join(SRC, '20260131 Recebimentos Selectivos.xlsx'))
nov = blocks(os.path.join(SRC, '20261130 Recebimentos Selectivos.xlsx'))
tes = {str(r[0]).strip(): r for r in openpyxl.load_workbook(os.path.join(SRC, '2026_Novembro_Mapa de Tesouraria.xlsx'), data_only=True)['Mapa Tesouraria'].iter_rows(min_row=1, max_row=40, values_only=True) if r[0]}
for k, lab in (('Folhas', '1. Folha de Coleta'), ('Transferencias', '2.1 Transferências Regulares')):
    nov[2026][k] = [float(v) if isinstance(v, (int, float)) and i < 11 else None for i, v in enumerate(tes[lab][1:13])]

def pick(blk, *names):
    for k, v in blk.items():
        if any(k.startswith(n) for n in names):
            return v
    return [None] * 12

rows = []
for ano, blk in ((2024, jan[2024]), (2025, jan[2025]), (2026, nov[2026])):
    folhas = pick(blk, 'Folhas'); transf = pick(blk, 'Transferencias')
    prazo = pick(blk, 'Depósitos Bancários - Conta a prazo')
    ordem = pick(blk, 'Depósitos Bancários - Conta à ordem')
    caixa = pick(blk, 'Caixa fim')
    pat = pick(blk, 'Patrimonio')
    orc = pick(blk, 'Budget 2026') if ano == 2026 else [None] * 12
    for i in range(12):
        if folhas[i] is None and transf[i] is None:
            continue
        p = pat[i] if (pat[i] not in (None, 0)) else None
        rows.append({
            'periodo': f'{ano}-{i+1:02d}', 'ano': ano, 'mes': i + 1, 'mes_nome': MES[i],
            'folhas': round(folhas[i] or 0, 2), 'transferencias': round(transf[i] or 0, 2),
            'total': round((folhas[i] or 0) + (transf[i] or 0), 2),
            'orcamento': round(orc[i], 2) if orc[i] else None,
            'conta_prazo': prazo[i] if ano > 2024 else None,
            'conta_ordem': round(ordem[i], 2) if ano > 2024 and ordem[i] is not None else None,
            'caixa': round(caixa[i], 2) if ano > 2024 and caixa[i] is not None else None,
            'fundo_reserva': 32000 if ano > 2024 else None,
            'patrimonio': round(p, 2) if ano > 2024 and p else None,
        })

code = open(__file__, encoding='utf-8').read()
out = {'rows': rows, 'meta': [
    {'label': 'build_data.py', 'value': code, 'type': 'code', 'lang': 'python'},
    {'label': 'Fontes', 'value': '20260131 Recebimentos Selectivos.xlsx (2024, 2025) e 20261130 Recebimentos Selectivos.xlsx (saldos de 2026), de Martin Müller (CFP); folhas e transferências de 2026 do 2026_Novembro_Mapa de Tesouraria.xlsx (IEL - Secretariado)'},
]}
json.dump(out, open(sys.argv[2], 'w', encoding='utf-8'), ensure_ascii=False)
print(len(rows), 'linhas')
