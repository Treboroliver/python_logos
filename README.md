# Python Logos — Processador de Textos para Logos

Aplicação desktop em Python (`tkinter` + `python-docx`) para preparar e corrigir documentos Word (`.docx`) destinados à importação como Personal Books no **Logos Bible Software**.

## Funcionalidades

- **Modo Livro Comum**:
  - Correção tipográfica de referências e preposições (ex.: `2 Cor` → `2Cor`).
  - Expansão e normalização automática de referências bíblicas (incluindo citações com `v.`/`vv.` e referências `LXX`).
  - Codificação de números GK (`[[GreekGK:G...]]` / `[[HebrewGK:H...]]`).
- **Modo Dicionário AMG**:
  - Limpeza de tags corrompidas/duplicadas.
  - Marcação de códigos Strong (`GreekStrongs` / `HebrewStrongs`).
  - Inserção automática de campos de glossa (`{{field-on:gloss}}` / `{{field-off:gloss}}`) e formatação em negrito.

O arquivo processado é salvo no mesmo diretório do original com o sufixo `_FinalLogos.docx`.

## Requisitos

- Python 3.8+ (com `tkinter`, geralmente incluído na instalação padrão do Python no Windows)
- `python-docx`

## Instalação

```bash
python -m venv .venv
```

Ative o ambiente virtual:

- **Windows (PowerShell):**
  ```powershell
  .\.venv\Scripts\Activate.ps1
  ```
- **Linux / macOS:**
  ```bash
  source .venv/bin/activate
  ```

Instale as dependências:

```bash
pip install -r requirements.txt
```

## Uso

```bash
python corretor_logos.py
```

1. Clique em **1. Selecionar Arquivo Word** e escolha um arquivo `.docx`.
2. Escolha o modo de processamento (**Livro Comum** ou **Dicionário AMG**) e as opções desejadas.
3. Clique em **PROCESSAR E LIMPAR**.
