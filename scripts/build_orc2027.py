"""Lê o 'Orçamento 2027.xlsx' (OneDrive do IEL - Secretariado) e arruma as despesas previstas
nas mesmas rubricas do mapa de tesouraria, para comparar com 2026. Só usa totais por rubrica."""
import openpyxl, json, sys

wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
geral = {}
for r in wb['Orçamento Geral'].iter_rows(values_only=True):
    vals = [v for v in r if v not in (None, '')]
    if len(vals) >= 2 and isinstance(vals[0], str) and isinstance(vals[1], (int, float)):
        geral.setdefault(vals[0].strip(), float(vals[1]))

adm = {}
for r in wb['Admin. & Recursos Humanos'].iter_rows(values_only=True):
    vals = [v for v in r if v not in (None, '')]
    if vals and isinstance(vals[0], str):
        nums = [v for v in vals[1:] if isinstance(v, (int, float))]
        if nums:
            adm.setdefault(vals[0].strip(), nums[-1])

g = lambda k: geral[k]
rows = [
    ('Secretariado e limpeza', 'Administração e pessoal', g('Secretariado') + g('Consumos Gerais (Higiene, limpeza)')),
    ('Edifício (MEO, EDP, SMAS, seguro)', 'Administração e pessoal', adm['Edificio']),
    ('Deslocações e transportes', 'Administração e pessoal', adm['Total Adm']),
    ('Gastos com pessoal', 'Administração e pessoal', adm['Totais RH']),
    ('4doze', 'Ministérios, obras e missões', g('4Doze')),
    ('Assistentes', 'Ministérios, obras e missões', g('Assistentes')),
    ('Escola Bíblica Dominical', 'Ministérios, obras e missões', g('Escola Bíblica Dominical')),
    ('Ensino e formação', 'Ministérios, obras e missões', g('Formação')),
    ('Eventos', 'Ministérios, obras e missões', g('Apoio a Ministérios & Eventos')),
    ('Grupo de Louvor', 'Ministérios, obras e missões', g('Grupo de Louvor')),
    ('Manutenção do templo', 'Ministérios, obras e missões', g('Manutenção do Edifício')),
    ('Missões gerais', 'Ministérios, obras e missões', g('Missões Gerais (Inclui obra social)')),
    ('Obras e melhoramentos', 'Ministérios, obras e missões', g('Obras e Melhoramentos')),
    ('Som e multimédia', 'Ministérios, obras e missões', g('Som, Multimédia e Stream')),
]
out = [{'rubrica': n, 'grupo': gr, 'orcamento_2027': round(v, 2)} for n, gr, v in rows]
total = round(sum(r['orcamento_2027'] for r in out), 2)
assert abs(total - g('Total de Gastos Previstos')) < 0.01, (total, g('Total de Gastos Previstos'))

code = open(__file__, encoding='utf-8').read()
json.dump({'rows': out, 'meta': [
    {'label': 'build_orc2027.py', 'value': code, 'type': 'code', 'lang': 'python'},
    {'label': 'Fonte', 'value': 'Orçamento 2027.xlsx, OneDrive do IEL - Secretariado, descarregado a 15/12/2026'},
    {'label': 'Apoio da Câmara de Mafra previsto', 'value': str(g('Apoio ao Associativismo (CMM)'))}]},
    open(sys.argv[2], 'w', encoding='utf-8'), ensure_ascii=False)
print(total, out)
