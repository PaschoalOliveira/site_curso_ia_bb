# -*- coding: utf-8 -*-
"""
Script de Geração de Dados Fictícios - Laboratório de IA para Gestores BB
Este script cria uma base de dados simulada para fins estritamente didáticos.
Não contém informações reais do Banco do Brasil ou de seus clientes.
"""

import os
import csv
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Define a semente para garantir reprodutibilidade nos dados simulados
random.seed(42)

# Cria a pasta de dados se não existir
os.makedirs("dados", exist_ok=True)

# Listas de cidades e estados por região para simulação
regioes_cidades = {
    "Sudeste": [
        ("São Paulo", "SP"), ("Rio de Janeiro", "RJ"), ("Belo Horizonte", "MG"),
        ("Campinas", "SP"), ("Santos", "SP"), ("Niterói", "RJ"), ("Juiz de Fora", "MG"),
        ("Vitória", "ES"), ("Ribeirão Preto", "SP"), ("Uberlândia", "MG")
    ],
    "Sul": [
        ("Porto Alegre", "RS"), ("Curitiba", "PR"), ("Florianópolis", "SC"),
        ("Joinville", "SC"), ("Caxias do Sul", "RS"), ("Londrina", "PR"), ("Maringá", "PR"),
        ("Pelotas", "RS"), ("Blumenau", "SC"), ("Ponta Grossa", "PR")
    ],
    "Nordeste": [
        ("Salvador", "BA"), ("Recife", "PE"), ("Fortaleza", "CE"),
        ("Natal", "RN"), ("João Pessoa", "PB"), ("Maceió", "AL"), ("Aracaju", "SE"),
        ("Feira de Santana", "BA"), ("Caruaru", "PE"), ("Campina Grande", "PB")
    ],
    "Centro-Oeste": [
        ("Brasília", "DF"), ("Goiânia", "GO"), ("Cuiabá", "MT"), ("Campo Grande", "MS"),
        ("Anápolis", "GO"), ("Rondonópolis", "MT"), ("Dourados", "MS"), ("Rio Verde", "GO"),
        ("Taguatinga", "DF"), ("Trindade", "GO")
    ],
    "Norte": [
        ("Manaus", "AM"), ("Belém", "PA"), ("Porto Velho", "RO"), ("Macapá", "AP"),
        ("Rio Branco", "AC"), ("Palmas", "TO"), ("Boa Vista", "RR"), ("Ananindeua", "PA"),
        ("Santarém", "PA"), ("Marabá", "PA")
    ]
}

# Comentários gerenciais possíveis dependendo das métricas
comentarios_positivos = [
    "Excelente desempenho operacional no mês. Destaque em vendas e investimentos.",
    "Alto índice de satisfação do cliente. Equipe engajada e atendimento ágil.",
    "Expansão expressiva de contas digitais ativas. Sucesso na migração de canais.",
    "Meta de vendas atingida antes do prazo regulamentar. Ótima performance comercial.",
    "Controle eficiente da inadimplência. Carteira de crédito de baixo risco."
]

comentarios_alertas = [
    "Taxa de inadimplência elevada. Necessário intensificar cobrança e rever limites.",
    "Tempo médio de atendimento acima do aceitável. Gargalo operacional identificado.",
    "Alto volume de reclamações concentrado em canais físicos. Necessário treinamento.",
    "Atingimento parcial da meta de vendas. Necessário reforço na prospecção comercial.",
    "Volume de investimentos abaixo do esperado para o porte da agência."
]

comentarios_neutros = [
    "Resultados dentro da média histórica. Estabilidade nos indicadores de satisfação.",
    "Operação estável com leve crescimento na base de contas digitais.",
    "Atividade regular no período, sem desvios significativos nas metas estabelecidas.",
    "Transição de gerência em andamento. Indicadores sob monitoramento contínuo.",
    "Perfil de clientes predominantemente conservador, com boa liquidez de investimentos."
]

dados = []

# Gerar 55 agências
for id_num in range(1, 56):
    id_agencia = f"{id_num:04d}"
    
    # Sorteia região
    regiao = random.choice(list(regioes_cidades.keys()))
    # Sorteia cidade e estado dessa região
    cidade, estado = random.choice(regioes_cidades[regiao])
    # Nome da agência
    nome_agencia = f"Ag. {cidade} Estilo" if id_num % 3 == 0 else f"Ag. {cidade} Centro"
    if id_num % 7 == 0:
        nome_agencia = f"Ag. {cidade} Empresarial"
        
    mes_referencia = "05/2026"
    
    # Métricas numéricas simuladas e correlacionadas
    qtd_clientes = random.randint(4000, 48000)
    # Atendimentos são uma fração dos clientes com alguma variação
    qtd_atendimentos = int(qtd_clientes * random.uniform(0.15, 0.35))
    
    # Reclamações têm relação com satisfação e tempo de atendimento
    # Vamos gerar reclamações e depois calcular satisfação com base nisso
    tempo_medio_atendimento = round(random.uniform(7.0, 29.0), 1)
    
    # Fator de estresse na agência
    fator_estresse = (tempo_medio_atendimento / 30.0) * random.uniform(0.8, 1.2)
    qtd_reclamacoes = int(qtd_atendimentos * fator_estresse * random.uniform(0.005, 0.018))
    # Garantir mínimo de reclamações
    qtd_reclamacoes = max(2, qtd_reclamacoes)
    
    # Satisfação calculada a partir de reclamações e tempo de atendimento
    satisfacao_base = 100 - (qtd_reclamacoes / qtd_atendimentos * 1500) - (tempo_medio_atendimento * 0.8)
    indice_satisfacao = round(max(55.0, min(99.8, satisfacao_base)), 1)
    
    # Negócios
    volume_credito = round(qtd_clientes * random.uniform(250.0, 650.0), 2)
    volume_investimentos = round(qtd_clientes * random.uniform(300.0, 950.0), 2)
    
    # Contas digitais ativas (fração de clientes)
    qtd_contas_digitais = int(qtd_clientes * random.uniform(0.40, 0.85))
    qtd_cartoes = int(qtd_atendimentos * random.uniform(0.08, 0.22))
    
    # Metas vs Vendas
    meta_vendas = round(random.uniform(400000.0, 4500000.0), 2)
    # Vendas realizadas dependem do desempenho simulado
    percentual_atingimento = random.uniform(0.70, 1.25)
    vendas_realizadas = round(meta_vendas * percentual_atingimento, 2)
    
    # Taxa de inadimplência (mais alta se vendas foram muito agressivas ou por azar)
    inad_base = random.uniform(1.2, 7.8)
    if percentual_atingimento > 1.15:
        inad_base += random.uniform(0.5, 2.0) # Vendas muito agressivas às vezes sobem inadimplência
    taxa_inadimplencia = round(max(0.8, min(10.5, inad_base)), 2)
    
    # Definir observação gerencial condizente
    if taxa_inadimplencia > 6.5 or tempo_medio_atendimento > 24.0 or qtd_reclamacoes > (qtd_atendimentos * 0.015) or percentual_atingimento < 0.80:
        observacao = random.choice(comentarios_alertas)
        # Ajusta observação para combinar com o maior problema
        if taxa_inadimplencia > 7.0:
            observacao = f"Inadimplência de {taxa_inadimplencia}% preocupa. Foco em recuperação de crédito e revisão de limites."
        elif tempo_medio_atendimento > 25.0:
            observacao = f"Tempo médio de atendimento crítico ({tempo_medio_atendimento} min). Necessário redimensionamento de equipe."
        elif percentual_atingimento < 0.80:
            observacao = f"Desvio na meta de vendas ({round(percentual_atingimento*100, 1)}% atingido). Ação de vendas emergencial requerida."
    elif percentual_atingimento >= 1.05 and indice_satisfacao > 88.0 and taxa_inadimplencia < 3.5:
        observacao = random.choice(comentarios_positivos)
        if percentual_atingimento > 1.20:
            observacao = f"Destaque nacional: {round(percentual_atingimento*100, 1)}% da meta de vendas realizada e NPS excelente."
    else:
        observacao = random.choice(comentarios_neutros)
        
    dados.append({
        "id_agencia": id_agencia,
        "nome_agencia": nome_agencia,
        "cidade": cidade,
        "estado": estado,
        "regiao": regiao,
        "mes_referencia": mes_referencia,
        "qtd_clientes": qtd_clientes,
        "qtd_atendimentos": qtd_atendimentos,
        "qtd_reclamacoes": qtd_reclamacoes,
        "volume_credito_concedido": volume_credito,
        "volume_investimentos": volume_investimentos,
        "qtd_contas_digitais_ativas": qtd_contas_digitais,
        "qtd_cartoes_emitidos": qtd_cartoes,
        "indice_satisfacao": indice_satisfacao,
        "meta_vendas": meta_vendas,
        "vendas_realizadas": vendas_realizadas,
        "taxa_inadimplencia": taxa_inadimplencia,
        "tempo_medio_atendimento_min": tempo_medio_atendimento,
        "observacao_gerencial": observacao
    })

# Lista de colunas na ordem desejada
colunas = [
    "id_agencia", "nome_agencia", "cidade", "estado", "regiao", "mes_referencia",
    "qtd_clientes", "qtd_atendimentos", "qtd_reclamacoes", "volume_credito_concedido",
    "volume_investimentos", "qtd_contas_digitais_ativas", "qtd_cartoes_emitidos",
    "indice_satisfacao", "meta_vendas", "vendas_realizadas", "taxa_inadimplencia",
    "tempo_medio_atendimento_min", "observacao_gerencial"
]

# 1. Gerar CSV
csv_path = "dados/dados_bancarios_agencias.csv"
with open(csv_path, mode="w", newline="", encoding="utf-8-sig") as csv_file:
    # Usando UTF-8-SIG para que o Excel em Português abra o CSV com acentos corretos diretamente
    writer = csv.DictWriter(csv_file, fieldnames=colunas, delimiter=";")
    writer.writeheader()
    for row in dados:
        writer.writerow(row)
print(f"CSV criado com sucesso em: {csv_path}")

# 2. Gerar Excel (XLSX) estruturado e com design profissional
xlsx_path = "dados/dados_bancarios_agencias.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "Dados Agências BB"

# Adicionar cabeçalhos
ws.append(colunas)

# Adicionar dados
for row in dados:
    ws.append([row[col] for col in colunas])

# --- Formatação Estética do Excel ---
# Paleta BB: Azul Escuro (#0038A8) e Amarelo (#FCE300), mas para tabelas usamos tons mais suaves
header_fill = PatternFill(start_color="002D80", end_color="002D80", fill_type="solid")
header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
zebra_fill = PatternFill(start_color="F2F5FA", end_color="F2F5FA", fill_type="solid")
white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

thin_border_side = Side(border_style="thin", color="CCCCCC")
thin_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)

# Aplicar estilos ao cabeçalho (Linha 1)
for col_idx in range(1, len(colunas) + 1):
    cell = ws.cell(row=1, column=col_idx)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Formatações específicas por coluna
# Formatos numéricos do Excel
fmt_inteiro = "#,##0"
fmt_monetario = '"R$"#,##0.00'
fmt_percentual = '0.00"%"'
fmt_decimal = '0.0'

# Mapeamento de formatos por coluna (1-based index)
col_formats = {
    1: ("@ ", "center"),      # id_agencia (texto)
    2: (None, "left"),        # nome_agencia
    3: (None, "left"),        # cidade
    4: (None, "center"),      # estado
    5: (None, "center"),      # regiao
    6: (None, "center"),      # mes_referencia
    7: (fmt_inteiro, "right"), # qtd_clientes
    8: (fmt_inteiro, "right"), # qtd_atendimentos
    9: (fmt_inteiro, "right"), # qtd_reclamacoes
    10: (fmt_monetario, "right"), # volume_credito_concedido
    11: (fmt_monetario, "right"), # volume_investimentos
    12: (fmt_inteiro, "right"), # qtd_contas_digitais_ativas
    13: (fmt_inteiro, "right"), # qtd_cartoes_emitidos
    14: (fmt_decimal, "right"), # indice_satisfacao
    15: (fmt_monetario, "right"), # meta_vendas
    16: (fmt_monetario, "right"), # vendas_realizadas
    17: (fmt_percentual, "right"), # taxa_inadimplencia
    18: (fmt_decimal, "right"), # tempo_medio_atendimento_min
    19: (None, "left")         # observacao_gerencial
}

# Aplicar estilos e formatação às células de dados (Linhas 2 a 56)
for row_idx in range(2, len(dados) + 2):
    is_zebra = (row_idx % 2 == 0)
    current_fill = zebra_fill if is_zebra else white_fill
    
    for col_idx in range(1, len(colunas) + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.fill = current_fill
        cell.border = thin_border
        cell.font = Font(name="Calibri", size=11)
        
        # Formatos e alinhamentos
        fmt, align = col_formats.get(col_idx, (None, "left"))
        if fmt:
            cell.number_format = fmt
        
        cell.alignment = Alignment(horizontal=align, vertical="center")

# Ajustar a largura das colunas dinamicamente
for col in ws.columns:
    max_len = 0
    col_letter = col[0].column_letter
    for cell in col:
        # Se for o cabeçalho ou valor formatado grande
        val_str = str(cell.value or '')
        if len(val_str) > max_len:
            max_len = len(val_str)
    # Dar uma folga
    ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

# Fixar altura da linha de cabeçalho
ws.row_dimensions[1].height = 28

# Salvar planilha
wb.save(xlsx_path)
print(f"Excel criado com sucesso em: {xlsx_path}")
print("Geração de dados concluída.")
