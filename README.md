# Automação de Relatório de Indicadores - Heart Disease

## Sobre o projeto

Esse projeto é a evolução do script de auditoria feito anteriormente (que usou SQL). Aqui, o objetivo foi automatizar o processo de limpeza dos dados e a geração de um relatório executivo em Excel usando Python. 

A base de dados tem 920 registros do dataset público Heart Disease (UCI). Durante a fase de auditoria, descobri que a instituição Switzerland tinha 100% dos exames de colesterol zerados (o que é clinicamente impossível) e que a VA Long Beach tinha uma pressão arterial zerada. O script em Python resolve isso de forma automática e gera os indicadores reais.

## O que o script faz

1. Lê o arquivo CSV original.
2. Substitui os valores zeros nas colunas de colesterol (`chol`) e pressão arterial (`trestbps`) por nulos (NaN), evitando que erros de digitação puxem a média real para baixo.
3. Calcula os indicadores gerais (total de pacientes, média de idade, média de colesterol e taxa de doentes).
4. Agrupa os indicadores por instituição de origem.
5. Exporta tudo para um arquivo `relatorio_heart_disease.xlsx`, com duas abas ("Resumo Geral" e "Indicadores por Fonte").
6. Formata o Excel automaticamente: deixa o cabeçalho azul com texto branco e ajusta a largura das colunas.

## Tecnologias utilizadas

- Python 3
- Pandas (manipulação dos dados)
- Openpyxl (criação e formatação do Excel)
- Ambiente virtual (venv)

## Como executar o projeto

1. Clone o repositório:
```bash
git clone https://github.com/pabloHfontes/automacao-relatorio-saude.git
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
python3 analise.py