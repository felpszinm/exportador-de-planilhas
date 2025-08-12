# SCRIPT DE EXPORTAÇÃO E PADRONIZAÇÃO DE PLANILHAS EXCEL
Autor: Felipe Martins  
Descrição: Este script automatiza a padronização, conversão de dados e sincronização de nomes entre duas abas de planilhas Excel (.xlsx). Ideal para controle de cadastros, especialmente em ambientes logísticos e operacionais.

---

📂 ESTRUTURA DE PASTAS RECOMENDADA:

export-cadastro/
├── main.py                         ← script principal
├── functions.py                    ← script com funções auxiliares
├── local-planilha-template/        ← Pasta para o template que vai usar
│   └── TEMPLATE-CADASTROS.xlsx     ← planilha modelo (com abas 'EXPORT' e 'GERAL')
├── local-planilha-export/          ← Pasta exportada do sistema pra ser adicionada
│   └── Motorista.xlsx              ← planilha com dados dos motoristas
├── README.txt
├── venv/                           ← ambiente virtual (opcional)

---

📌 FUNCIONAMENTO:

O sistema importa dados da aba `Data` da planilha **Motorista.xlsx** e preenche as abas `EXPORT` e `GERAL` da planilha modelo **TEMPLATE-CADASTROS.xlsx**, realizando:
- Conversão de datas para o padrão brasileiro
- Padronização de nomes (caixa alta)
- Atualização de colunas relacionadas
- Limpeza de planilhas antes do preenchimento (opcional)

---

📎 REQUISITOS OBRIGATÓRIOS:

1. A planilha `Motorista.xlsx` deve estar na pasta:
   local-planilha-export/Motorista.xlsx
   Com a aba `Data`, contendo:
   - Coluna A: Data (formato YYYY-MM-DD)
   - Coluna B: Nome (será convertido para MAIÚSCULAS)
   - Coluna C: Base
   - Coluna D: Departamento
   - Coluna E: Observações/Comentários

2. A planilha `TEMPLATE-CADASTROS.xlsx` deve estar na pasta:
   local-planilha-template/TEMPLATE-CADASTROS.xlsx
   Com as abas:
   - `EXPORT`
   - `GERAL` (para nomes padronizados)

---

⚙️ FUNÇÕES UTILIZADAS (functions.py):

- convert_date_to_brazilian(date)
  Converte uma data no formato YYYY-MM-DD para DD/MM/YYYY.

- process_row(row, export, template_export)
  Lê uma linha da aba Data e transfere os dados para EXPORT, com conversão de data e nome em caixa alta.

- update_names(row, template_export, template_geral)
  Atualiza a aba GERAL com o nome padronizado que foi escrito na aba EXPORT.

- process_sheet(export, template_export, template_geral)
  Percorre toda a planilha Motorista.xlsx, executando process_row e update_names para cada linha.

- clean_sheet(row, template_export, template_geral)
  Limpa os valores de uma linha específica nas abas EXPORT e GERAL.

- process_clean(template_export, template_geral)
  Percorre toda a planilha e executa a limpeza das linhas existentes.

---

🔁 FLUXO DO PROCESSO (main.py):

1. Abre as duas planilhas com openpyxl.
2. Tenta acessar as abas Data, EXPORT e GERAL.
3. Executa a limpeza dos dados existentes (opcional e recomendado).
4. Processa linha a linha:
   - Converte datas
   - Padroniza nomes
   - Preenche abas
5. Salva as alterações nas duas planilhas.

---

🚨 TRATAMENTO DE ERROS:

| Tipo de Erro         | Mensagem                          | Causa Comum                                              |
|----------------------|-----------------------------------|----------------------------------------------------------|
| PermissionError      | "Não é possível abrir o arquivo"  | A planilha está aberta no Excel — feche e tente de novo. |
| FileNotFoundError    | "Arquivo não localizado"          | A planilha não está na pasta esperada.                   |
| ValueError           | "Data inválida!"                  | A data não está no formato YYYY-MM-DD ou está vazia.     |

---

🚀 COMO USAR O PROGRAMA

### OPCIONAL: Ambiente de desenvolvimento

1. Instale as dependências:
   pip install openpyxl

2. Execute o script:
   python main.py

---

### COMO CRIAR UM EXECUTÁVEL (.EXE)

1. Instale o PyInstaller:
   pip install pyinstaller

2. Gere o executável:
   pyinstaller --onefile main.py

3. Copie o dist/main.exe para a estrutura abaixo:

exportador/
├── exportador.exe
├── local-planilha-template/
│   └── TEMPLATE-CADASTROS.xlsx
├── local-planilha-export/
│   └── Motorista.xlsx

4. Execute com duplo clique em exportador.exe.

