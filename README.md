# DuoFiltro

Sistema desktop para automatizar a comparação entre documentos oficiais em Word e planilhas em Excel, com atualização automática de informações relacionadas a nomeações, exonerações e dados do DODF.

## Visão geral

O DuoFiltro foi desenvolvido para reduzir o trabalho manual na atualização de planilhas administrativas. A aplicação lê o conteúdo de um arquivo Word, identifica atos e informações do DODF, compara essas informações com os dados da planilha Excel e preenche os campos correspondentes automaticamente.

## Funcionalidades

- Seleção de arquivo Excel (.xlsx)
- Seleção de arquivo Word (.docx)
- Leitura automática do texto do documento
- Extração de dados como:
  - número do DODF
  - data do DODF
  - movimentações de exoneração e nomeação
  - códigos SIGRH
- Atualização automática dos campos da planilha
- Marcação de trechos concluídos no arquivo Word com o texto `[CONCLUÍDO]`
- Interface gráfica simples e prática com CustomTkinter

## Fluxo de uso

1. Abra o programa.
2. Selecione a planilha Excel.
3. Selecione o documento Word com os atos oficiais.
4. Clique em "Comparar e Preencher".
5. O sistema realiza a leitura e atualiza os registros conforme os dados encontrados.

## Tecnologias utilizadas

- Python
- Tkinter
- CustomTkinter
- openpyxl
- python-docx
- Expressões regulares (Regex)

## Requisitos

Certifique-se de que o ambiente Python tenha as bibliotecas abaixo instaladas:

```bash
pip install customtkinter openpyxl python-docx
```

## Execução

No diretório do projeto, execute:

```bash
python app.py
```

## Estrutura do projeto

```text
DuoFiltro/
├── app.py
├── README.md
├── .gitignore
├── build/
├── dist/
├── .venv/
└── arquivos de apoio do projeto
```

## Observações importantes

- A planilha deve conter colunas com os nomes:
  - `FUNCAO`
  - `NOME`
  - `DATA DODF`
  - `DODF Nº`
  - `NOMEADO`
- O documento Word deve seguir um padrão textual com cabeçalho do DODF e menções como `EXONERAR` ou `NOMEAR` relacionadas ao código SIGRH.
- É recomendável manter cópia de segurança dos arquivos antes de executar a atualização automática.

## Licença

Este projeto foi desenvolvido para uso interno e pode ser adaptado conforme a necessidade da organização.

## Autor

Julio Slima
