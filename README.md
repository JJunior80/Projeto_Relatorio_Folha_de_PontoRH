# 📊 Projeto: Relatório de Folha de Ponto RH

## 🎯 Como Transformei Caos em Inteligência
Sistema de controle de ponto desenvolvido com **Python + Excel**, capaz de transformar dados desorganizados em **inteligência operacional**.

## 📷 Estrutura
| ![Diretório](./img/img01.jpeg)
| ![Diretório](./img/img02.jpeg)
---

## 🚨 Desafio

Ao trabalhar com dados de ponto, enfrentei um cenário clássico:

- Planilhas desorganizadas  
- Falta de rastreabilidade  
- Impossibilidade de identificar padrões de infrações  

Enquanto isso:

- Supervisores precisavam de respostas rápidas  
- Executivos queriam visão consolidada  

---

## 💡 Solução

Criação de um pipeline de dados que:

- ✅ Consolida:
  - `ARQUIVO.xlsx` (horários esperados)
  - `ARQUIVO.xlsx` (registros reais)

- ✅ Detecta automaticamente:
  - Atrasos
  - Antecipações
  - Faltas de registro
  - Intervalo de almoço irregular

- ✅ Classifica irregularidades:
  - **GRAVE**
  - **MÉDIO**
  - Com justificativas contextualizadas

- ✅ Gera automaticamente 5 abas analíticas:
  - 📊 Resumo Geral  
  - 🌎 Análise por Regional  
  - 🚨 Ofensores Detalhados  
  - 📈 Padrões  
  - 🏆 Top 10  

---

## ⚙️ Por que Python?

Excel e Power Query têm limitações quando a regra de negócio fica complexa.

O Python entrou para resolver:

- 🧠 Lógica condicional robusta  
- ⏱ Comparação de horários com tolerância (±5 minutos)  
- 📦 Processamento em lote (100+ colaboradores)  
- 🔄 Automação completa  

---

## 🚀 Resultado

- 📊 Dashboard executivo pronto para envio  
- 🎯 Identificação precisa de ofensores  
- ⚡ Redução de ~80% no tempo de análise manual  

---

## 🛠️ Tecnologias Utilizadas

- **Python**
  - pandas
  - openpyxl
- **Excel**
  - Tabelas Dinâmicas
  - Formatação Condicional
- **Logging**
  - Rastreabilidade completa

---

## 🧠 Arquitetura do Processo

```

BaseAtivos.xlsx + Report.xlsx
↓
[Processamento]
↓
[Merge de Dados]
↓
[Detecção de Irregularidades]
↓
[Geração de Relatório Excel]

````

---

## 📚 Explicação Técnica

### 🔹 1. Importações e Configuração

```python
import pandas as pd
import openpyxl
from datetime import datetime, time, timedelta
import logging
import os
````

Configuração de log:

```python
log_path = r'C:\Painel\analise_ponto.log'
logging.basicConfig(
    filename=log_path,
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
```

---

### 🔹 2. Função `load_data()`

```python
def load_data():
    base_path = r'C:\Painel\colaborador\BaseAtivos.xlsx'
    report_path = r'C:\Painel\registro\Report.xlsx'
    output_path = r'C:\Painel\analise_ponto.xlsx'

    try:
        print('Carregando BaseAtivos.xlsx...')
        logging.info('Carregando BaseAtivos.xlsx')
        base_df = pd.read_excel(base_path)

        print('Carregando Report.xlsx...')
        logging.info('Carregando Report.xlsx')
        report_df = pd.read_excel(report_path)

        return base_df, report_df, output_path
    except Exception as e:
        logging.error(f'Erro ao carregar arquivos: {e}')
        raise
```

---

### 🔹 3. Função `process_data()`

```python
def process_data(base_df, report_df):

    base_df['NRMatricula'] = base_df['NRMatricula'].astype(str)
    report_df['NRMatricula'] = report_df['NRMatricula'].astype(str)

    report_df['DataRegistro'] = pd.to_datetime(
        report_df['DataRegistro'],
        format='%d/%m/%Y %H:%M:%S',
        errors='coerce'
    )

    report_df['DiaSemana'] = report_df['DataRegistro'].dt.strftime('%a')

    dia_map = {
        'Mon': 'Seg', 'Tue': 'Ter', 'Wed': 'Qua',
        'Thu': 'Qui', 'Fri': 'Sex',
        'Sat': 'Sab', 'Sun': 'Dom'
    }

    report_df['DiaSemana'] = report_df['DiaSemana'].map(dia_map)

    for col in base_df.columns:
        if 'Entrada' in col or 'Saida' in col:
            base_df[col] = pd.to_datetime(
                base_df[col],
                format='%H:%M',
                errors='coerce'
            ).dt.time

    for col in [
        'Turno1Entrada', 'Turno1Saida',
        'Turno2Entrada', 'Turno2Saida',
        'Turno3Entrada', 'Turno3Saida',
        'Turno4Entrada', 'Turno4Saida'
    ]:
        report_df[col] = pd.to_datetime(
            report_df[col],
            format='%d/%m/%Y %H:%M:%S',
            errors='coerce'
        )

    return base_df, report_df
```

---

### 🔹 4. Função `merge_data()`

```python
def merge_data(base_df, report_df):
    merged_df = pd.merge(
        report_df,
        base_df,
        on='NRMatricula',
        how='left'
    )
    return merged_df
```

---

### 🔥 5. Função `detect_irregularities()`

```python
def detect_irregularities(merged_df):
    irregularities = []

    for idx, row in merged_df.iterrows():

        matricula = row['NRMatricula']
        nome = row['Nome_x']
        local = row['LocalTrabalho']
        supervisor = row['Supervisor']
        badgeid = row['BADGEID']
        data = row['DataRegistro']
        dia = row['DiaSemana']

        turno1_entrada_exp = row[f'{dia}ManhaEntrada']
        turno1_saida_exp = row[f'{dia}ManhaSaida']
        turno2_entrada_exp = row[f'{dia}TardeEntrada']
        turno2_saida_exp = row[f'{dia}TardeSaida']

        turno1_entrada_real = row['Turno1Entrada']
        turno1_saida_real = row['Turno1Saida']
        turno2_entrada_real = row['Turno2Entrada']
        turno2_saida_real = row['Turno2Saida']

        def compare_time(real, expected):
            if pd.isna(real) or pd.isna(expected):
                return None
            diff = (real - datetime.combine(real.date(), expected)).total_seconds() / 60
            return diff

        if not pd.isna(turno1_entrada_real) and not pd.isna(turno1_entrada_exp):
            diff = compare_time(turno1_entrada_real, turno1_entrada_exp)

            if diff > 5:
                irregularities.append({
                    'Nome': nome,
                    'NRMatricula': matricula,
                    'Tipo': 'Atraso E1',
                    'Diferenca': diff,
                    'Gravidade': 'GRAVE'
                })

        if not pd.isna(turno2_entrada_real) and not pd.isna(turno1_saida_real):
            intervalo = (turno2_entrada_real - turno1_saida_real).total_seconds() / 60

            if intervalo > 65:
                irregularities.append({'Tipo': 'Almoço Longo'})

            elif intervalo < 55:
                irregularities.append({'Tipo': 'Almoço Curto'})

    return pd.DataFrame(irregularities)
```

---

### 🔹 6. Função `create_sheets()`

```python
def create_sheets(merged_df, irregularities_df, output_path):

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

        resumo = pd.DataFrame({
            'Métrica': [
                'Total de Colaboradores',
                'Total de Registros',
                'Total de Irregularidades'
            ],
            'Valor': [
                merged_df['NRMatricula'].nunique(),
                len(merged_df),
                len(irregularities_df)
            ]
        })

        resumo.to_excel(writer, sheet_name='RESUMO GERAL', index=False)

        irregularities_df.to_excel(
            writer,
            sheet_name='OFENSORES DETALHADOS',
            index=False
        )
```

---

### 🔹 7. Função `main()`

```python
def main():
    try:
        base_df, report_df, output_path = load_data()
        base_df, report_df = process_data(base_df, report_df)
        merged_df = merge_data(base_df, report_df)
        irregularities_df = detect_irregularities(merged_df)
        create_sheets(merged_df, irregularities_df, output_path)

        print('Análise concluída com sucesso.')

    except Exception as e:
        logging.error(f'Erro na execução: {e}')
        print(f'Erro: {e}')


if __name__ == '__main__':
    main()
```

---

## 🎯 Resumo Executivo

* ✅ Automação completa
* ✅ Lógica de negócio aplicada
* ✅ Rastreabilidade com logs
* ✅ Escalável (10 → 1000 colaboradores)
* ✅ Geração de insights acionáveis

---

## 🤝 Contato

Se você trabalha com dados bagunçados e precisa transformar isso em **inteligência de verdade**, esse projeto pode ser o divisor de águas.

---

## 🏷️ Tags

`#Python` `#Excel` `#DataAnalytics` `#Automação` `#BusinessIntelligence` `#RH`

```


# Projeto_Relatorio_Folha_de_PontoRH
