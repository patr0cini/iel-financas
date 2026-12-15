"""Lê o Mapa de Tesouraria de novembro de 2026 da IEL (cumulativo, jan–nov) e tira, por mês,
os recebimentos, os pagamentos por rubrica e o saldo. Só usa totais por rubrica:
as linhas de remuneração por pessoa ficam de fora."""
import openpyxl, json, sys

SRC, OUT = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb['Mapa Tesouraria']
rows = {i: r for i, r in enumerate(ws.iter_rows(min_row=1, max_row=113, values_only=True), 1)}

def months(i):
    return [float(v) if isinstance(v, (int, float)) else 0.0 for v in rows[i][1:12]]  # JAN..NOV

def label(i):
    return str(rows[i][0]).strip()

assert label(18).startswith('1. Folha') and label(34) == 'Total de Recebimentos' and label(111) == 'Total de pagamentos'

# (linha da despesa, nome, grupo, linha do orçamento anual -> coluna 'Orçamento')
DESP = [
    (38, 'Secretariado e limpeza', 'Administração e pessoal', 38),
    (47, 'Edifício (MEO, EDP, SMAS, seguro)', 'Administração e pessoal', 46),
    (53, 'Deslocações e transportes', 'Administração e pessoal', 52),
    (61, 'Gastos com pessoal', 'Administração e pessoal', 60),
    (74, 'Despesas bancárias', 'Administração e pessoal', None),
    (75, 'Outras despesas administrativas', 'Administração e pessoal', None),
    (79, '4doze', 'Ministérios, obras e missões', 78),
    (81, 'Assistentes', 'Ministérios, obras e missões', 80),
    (83, 'Escola Bíblica Dominical', 'Ministérios, obras e missões', 82),
    (85, 'Ensino e formação', 'Ministérios, obras e missões', 84),
    (89, 'Eventos', 'Ministérios, obras e missões', 88),
    (91, 'Grupo de Louvor', 'Ministérios, obras e missões', 90),
    (95, 'Manutenção do templo', 'Ministérios, obras e missões', 94),
    (98, 'Missões gerais', 'Ministérios, obras e missões', 97),
    (104, 'Obras e melhoramentos', 'Ministérios, obras e missões', 103),
    (106, 'Som e multimédia', 'Ministérios, obras e missões', 105),
]
REC = [(18, 'Folhas de coleta'), (19, 'Transferências regulares'), (22, 'Outras entradas'),
       (31, 'Livraria'), (33, 'Juros do depósito à ordem')]

def budget(i):
    if i is None:
        return 0.0
    v = rows[i][14]
    return float(v) if isinstance(v, (int, float)) else 0.0

out = []
for i, nome in REC:
    for m, v in enumerate(months(i), 1):
        out.append({'mes': m, 'tipo': 'recebimento', 'grupo': 'Recebimentos', 'rubrica': nome,
                    'valor': round(v, 2), 'orcamento_anual': None})
for i, nome, grupo, bi in DESP:
    b = round(budget(bi), 2)
    for m, v in enumerate(months(i), 1):
        out.append({'mes': m, 'tipo': 'pagamento', 'grupo': grupo, 'rubrica': nome,
                    'valor': round(v, 2), 'orcamento_anual': b})
for m, v in enumerate(months(110), 1):
    out.append({'mes': m, 'tipo': 'neutro', 'grupo': 'Movimentos neutros', 'rubrica': 'Movimentos neutros (saldo)',
                'valor': round(v, 2), 'orcamento_anual': None})

# Controlo: as rubricas somam os totais da folha
rec_tot, pag_tot = months(34), months(111)
for m in range(11):
    r = sum(x['valor'] for x in out if x['mes'] == m + 1 and x['tipo'] == 'recebimento')
    p = sum(x['valor'] for x in out if x['mes'] == m + 1 and x['tipo'] in ('pagamento', 'neutro'))
    assert abs(r - rec_tot[m]) < 0.05, (m, r, rec_tot[m])
    assert abs(p - pag_tot[m]) < 0.05, (m, p, pag_tot[m])

extras = []
wx = wb['Aprovações Extra']
for r in wx.iter_rows(values_only=True):
    if isinstance(r[1], (int, float)) and r[0]:
        extras.append({'departamento': str(r[0]).strip(), 'valor': round(float(r[1]), 2),
                       'data': r[2].strftime('%Y-%m-%d') if hasattr(r[2], 'strftime') else None,
                       'nota': str(r[3]).strip() if r[3] else ''})

code = open(__file__, encoding='utf-8').read()
json.dump({'rows': out, 'meta': [
    {'label': 'build_tesouraria.py', 'value': code, 'type': 'code', 'lang': 'python'},
    {'label': 'Fonte', 'value': '2026_Novembro_Mapa de Tesouraria.xlsx, folha "Mapa Tesouraria", enviado pelo IEL - Secretariado a 02/12/2026'}]},
    open(OUT, 'w', encoding='utf-8'), ensure_ascii=False)
json.dump({'rows': extras, 'meta': [{'label': 'Fonte', 'value': '2026_Novembro_Mapa de Tesouraria.xlsx, folha "Aprovações Extra"'}]},
          open(OUT.replace('.json', '_extras.json'), 'w', encoding='utf-8'), ensure_ascii=False)
print(len(out), 'linhas;', len(extras), 'aprovações extra')
