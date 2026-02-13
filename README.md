# COPLAN — Relatório Fácil (Excel → Excel formatado + PDF)

Esse projeto nasceu de uma dor bem prática: pegar planilhas “brutas” (cabeçalho variando, colunas repetidas e estrutura inconsistente) e gerar um relatório padronizado **pronto para imprimir** — com tabela formatada, totais e um gráfico de apoio.

O fluxo é simples: selecionar os Excels, escolher a pasta de saída e clicar em **Executar**.

> Importante: a conversão para PDF usa **Microsoft Excel via COM (pywin32)**.  
> Ou seja: roda em **Windows** e exige **Excel instalado**.

---

## O que ele faz (na prática)

- Lê arquivos `.xlsx` brutos (padrão com colunas tipo `Qtde SS`, `Qtde OS`, etc.)
- Detecta automaticamente a linha do cabeçalho (procura por `QTDE SS` e `QTDE OS`)
- Puxa o **nome do serviço** da coluna B (primeira linha com texto após o cabeçalho)
- Normaliza e filtra por uma lista fixa de **subprefeituras**
- Agrega os valores por subprefeitura (soma)
- Gera um Excel final com:
  - título + layout de impressão (A4 paisagem, fit-to-page)
  - tabela principal (subprefeitura + empresa)
  - linha de total geral
  - tabela agregada por empresa (dinâmica)
  - gráfico em PNG embutido na planilha (matplotlib)
- Exporta o Excel final para PDF usando o Excel (COM)

---

## Requisitos

- **Windows**
- **Microsoft Excel instalado**
- Python 3.10+  
  (funciona com 3.13 também, mas 3.10/3.11 costuma dar menos problema com dependências)
- Dependências:
  - `pandas`
  - `openpyxl`
  - `matplotlib`
  - `pywin32` (obrigatório para PDF)

---

## Como rodar

### Opção A — Conda (recomendado)
```bash
conda create -n relatoriofacil python=3.11 -y
conda activate relatoriofacil
pip install -r requirements.txt
python app_gerador_pdf.py

## venv (Windows)

python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app_gerador_pdf.py

Se o pywin32 der problema: pip install pywin32

---

### Estrutura do projeto

app_gerador_pdf.py
Script principal: leitura do bruto, tratamento, montagem do Excel final, export PDF e interface Tkinter.

app_gerador_pdf.ipynb
Notebook para teste/experimentação (não é obrigatório para rodar).

app_gerador_pdf.spec
Arquivo do PyInstaller (se você quiser gerar .exe).

dados/
Arquivos de entrada (idealmente somente exemplos fictícios se o repo for público).

saidas/
Pasta onde os relatórios gerados vão parar (normalmente fica no .gitignore).

---

### Pontos-chave do código (pra quem for ler sem sofrer)

achar_header_row()
Encontra onde começa o cabeçalho real da planilha.

obter_nome_servico()
Varre a coluna B após o cabeçalho e identifica o nome do serviço.

ler_bruto_mapear()
Lê o bruto, define a coluna de subprefeitura (geralmente Unnamed: 2), detecta colunas SS/OS e agrega.

montar_saida_excel()
Aplica estilo e monta o layout final (inclui gráfico embutido como imagem).

converter_excel_para_pdf()
Exporta para PDF via Excel/COM (pywin32).