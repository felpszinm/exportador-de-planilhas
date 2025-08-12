from datetime import datetime

# Função para conversão de data americana para brasileira.
def convert_date_to_brazilian(american_date):
    try:
        # Tenta transformar a data americana em data brasileira:
        american_date = datetime.strptime(american_date, '%Y-%m-%d')
        brazilian_date = datetime.strftime(american_date, '%d/%m/%Y')
        return brazilian_date
    except ValueError:
        # Se caso der erro, retorna 'Data Inválida'
        return 'Data inválida!'

# Função que faz a limpeza da planilha de exportação dentro do 'template':
def clean_sheet(row: int, template_export, template_geral):
    template_export.cell(row, column=1).value = ''
    template_export.cell(row, column=2).value = ''
    template_export.cell(row, column=3).value = ''
    template_export.cell(row, column=4).value = ''
    template_export.cell(row, column=5).value = ''
    template_export.cell(row, column=6).value = ''

    # Apaga os nomes da coluna 'GERAL' em 'template'.
    template_geral.cell(row, column=2).value = ''

# Função que processa todas as linhas em EXPORT dentro de 'template' e adiciona os valores novos:
def process_row(row: int, export, template_export):
    american_date = export.cell(row, column=1).value
    brazilian_date = convert_date_to_brazilian(american_date)

    name = export.cell(row, column=2).value.upper()
    base = export.cell(row, column=3).value
    dept = export.cell(row, column=4).value
    coments = export.cell(row, column=5).value


    template_export.cell(row, column=1).value = american_date
    template_export.cell(row, column=2).value = name
    template_export.cell(row, column=3).value = base
    template_export.cell(row, column=4).value = dept
    template_export.cell(row, column=5).value = coments
    template_export.cell(row, column=6).value = brazilian_date

# Atualiza os nomes no cabeçario 'nome', e deixa todos maiúsculo:
def update_names(row: int, template_export, template_geral):
    name = template_export.cell(row, column=2).value.upper()
    template_geral.cell(row, column=2).value = name

# Carrega os programas de atualizar as linhas e nomes dentro da planilha:
def process_sheet(export, template_export, template_geral):
    for row in range(2, export.max_row + 1):
        process_row(row, export, template_export)
        update_names(row, template_export, template_geral)

# Faz a limpeza de todas as colunas do template em 'EXPORT' + o cabeçario 'nome' em GERAL:
def process_clean(template_export, template_geral):
    for row in range(2, template_geral.max_row + 1):
        clean_sheet(row, template_export, template_geral)