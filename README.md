# Automação de Repasse Médico (Wareline to Excel)

![Python Version](https://img.shields.io/badge/python-3.x-blue.svg)
![Pandas](https://img.shields.io/badge/pandas-data_manipulation-150458.svg)
![Status](https://img.shields.io/badge/status-ativo-success.svg)

Este projeto automatiza a extração de dados de demonstrativos de repasse médico em formato PDF (sistema Wareline). O script transforma relatórios extensos (90 a 120 páginas) em planilhas de Excel limpas e estruturadas, tratando inconsistências comuns como células mescladas, dados faltantes e descrições quebradas.

## Objetivo
Facilitar o trabalho do setor de faturamento e repasse, convertendo arquivos PDF de difícil manipulação em tabelas de dados que permitem análises rápidas, somatórios automáticos, tabelas dinâmicas e filtros por médico ou convênio.

## Tecnologias Utilizadas
* **Python 3.x**
* **pdfplumber**: Extração de texto de alta precisão baseada em layout visual.
* **Pandas**: Estruturação, limpeza e manipulação de tabelas.
* **XlsxWriter**: Formatação visual personalizada do arquivo de saída.
* **RegEx (re)**: Localização de padrões complexos de texto (CRM, datas, faturas e valores).

## Funcionalidades Principais
1. **Memória de Contexto:** O script "lembra" o nome do médico, do paciente e do convênio enquanto percorre as páginas, preenchendo automaticamente as linhas onde o sistema omite essas informações.
2. **Dicionário de Procedimentos e Textos Quebrados:** Captura concatena automaticamente textos de procedimentos que ocupam mais de uma linha no PDF original.
3. **Conversão de Valores Brasileira:** Tratamento automático de formatos numéricos (de `1.500,00` para floats operacionais).
4. **Formatação Automática de Excel:**
   - Células com valores formatados diretamente como Moeda (R$) prontos para cálculos.
   - Cabeçalho em tom pastel (Verde suave).
   - Filtros de coluna ativados por padrão.
   - Ajuste automático de largura (Auto-fit) para leitura imediata.

## Estrutura do Projeto
```text
/
├── conversor_repasse.py     # Script principal
├── README.md                # Documentação
├── pdfs_para_processar/     # (Crie esta pasta) Coloque os PDFs originais aqui
└── resultados_excel/        # (Gerada automaticamente) Planilhas formatadas
