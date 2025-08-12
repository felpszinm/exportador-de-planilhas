from openpyxl import load_workbook
from time import sleep
from functions import process_sheet, process_clean
import os

# Caminhos relativos para as planilhas
FILE_PATH = os.path.join("local-planilha-template", "TEMPLATE-CADASTROS.xlsx")
EXPORTED_FILE = os.path.join("local-planilha-export", "Motorista.xlsx")
    
# Abro as planilhas de Template e Motorista:
try:
    template_file = load_workbook(FILE_PATH)
    export_file = load_workbook(EXPORTED_FILE)
except(PermissionError, FileNotFoundError):
    if PermissionError:
        raise PermissionError('Não é possível abrir o arquivo! Por favor, Feche seu excel.')
    else:
        raise FileNotFoundError('Arquivo não localizado!')

# Variáveis template_file:
template_export = template_file['EXPORT']
template_geral = template_file['GERAL']

# Variáveis export_file:
export = export_file['Data']

# Altera o valor do cabeçario para 'Criado em'
template_export.cell(1, column=6).value = 'Criado em'

# Processo ambas as planilhas, e dentro da função preencho com os valores pego em 'export', para 'template_export'.
process_clean(template_export, template_geral)
process_sheet(export, template_export, template_geral)

# Salvando as planilhas:
print('Salvando novos dados da planilha...')
sleep(2)
template_file.save(FILE_PATH)
export_file.save(EXPORTED_FILE)
print('Planilha salva!')

