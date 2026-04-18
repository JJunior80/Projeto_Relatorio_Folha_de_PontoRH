import pandas as pd
import openpyxl
from openpyxl import Workbook
from datetime import datetime, time, timedelta
import logging
import os

# Configuração de logging
log_path = r'C:\Painel\analise_ponto.log'
logging.basicConfig(filename=log_path, level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# Caminhos dos arquivos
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

# Processamento de dados
def process_data(base_df, report_df):
    # Converter NRMatricula para string
    base_df['NRMatricula'] = base_df['NRMatricula'].astype(str)
    report_df['NRMatricula'] = report_df['NRMatricula'].astype(str)
   
    # Converter DataRegistro para datetime
    report_df['DataRegistro'] = pd.to_datetime(report_df['DataRegistro'], format='%d/%m/%Y %H:%M:%S', errors='coerce')
   
    # Extrair dia da semana
    report_df['DiaSemana'] = report_df['DataRegistro'].dt.strftime('%a')
    # Mapear para português
    dia_map = {'Mon': 'Seg', 'Tue': 'Ter', 'Wed': 'Qua', 'Thu': 'Qui', 'Fri': 'Sex', 'Sat': 'Sab', 'Sun': 'Dom'}
    report_df['DiaSemana'] = report_df['DiaSemana'].map(dia_map)
   
    # Converter horários esperados para time
    for col in base_df.columns:
        if 'Entrada' in col or 'Saida' in col:
            base_df[col] = pd.to_datetime(base_df[col], format='%H:%M', errors='coerce').dt.time
   
    # Converter horários reais para datetime
    for col in ['Turno1Entrada', 'Turno1Saida', 'Turno2Entrada', 'Turno2Saida', 'Turno3Entrada', 'Turno3Saida', 'Turno4Entrada', 'Turno4Saida']:
        report_df[col] = pd.to_datetime(report_df[col], format='%d/%m/%Y %H:%M:%S', errors='coerce')
   
    return base_df, report_df

# Merge
def merge_data(base_df, report_df):
    merged_df = pd.merge(report_df, base_df, on='NRMatricula', how='left')
    return merged_df

# Detectar irregularidades - UPGRADE AQUI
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
       
        # Horários esperados
        turno1_entrada_exp = row[f'{dia}ManhaEntrada']
        turno1_saida_exp = row[f'{dia}ManhaSaida']
        turno2_entrada_exp = row[f'{dia}TardeEntrada']
        turno2_saida_exp = row[f'{dia}TardeSaida']
       
        # Horários reais
        turno1_entrada_real = row['Turno1Entrada']
        turno1_saida_real = row['Turno1Saida']
        turno2_entrada_real = row['Turno2Entrada']
        turno2_saida_real = row['Turno2Saida']
        turno3_entrada = row['Turno3Entrada']
        turno4_entrada = row['Turno4Entrada']
       
        # Função para comparar com tolerância
        def compare_time(real, expected, tolerance_min=5):
            if pd.isna(real) or pd.isna(expected):
                return None
            diff = (real - datetime.combine(real.date(), expected)).total_seconds() / 60
            return diff
       
        # Determinar registros presentes
        registros = []
        if not pd.isna(turno1_entrada_real):
            registros.append('E1')
        if not pd.isna(turno1_saida_real):
            registros.append('S1')
        if not pd.isna(turno2_entrada_real):
            registros.append('E2')
        if not pd.isna(turno2_saida_real):
            registros.append('S2')
        registros_str = ', '.join(registros) if registros else 'Nenhum'
       
        # Verificações para E1
        if not pd.isna(turno1_entrada_real) and not pd.isna(turno1_entrada_exp):
            diff = compare_time(turno1_entrada_real, turno1_entrada_exp)
            if diff > 5:
                irregularities.append({
                    'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                    'Tipo': 'Atraso E1', 'Data': data, 'HorarioPrevisto': turno1_entrada_exp, 'HorarioReal': turno1_entrada_real,
                    'Diferenca': diff, 'Gravidade': 'GRAVE', 'Justificativa': f'Chegou {diff:.0f} minutos atrasado na entrada do turno matinal',
                    'Registros': registros_str
                })
            elif diff < -5:
                irregularities.append({
                    'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                    'Tipo': 'Antecipação E1', 'Data': data, 'HorarioPrevisto': turno1_entrada_exp, 'HorarioReal': turno1_entrada_real,
                    'Diferenca': diff, 'Gravidade': 'MÉDIO', 'Justificativa': f'Entrou {abs(diff):.0f} minutos antes do horário previsto',
                    'Registros': registros_str
                })
       
        # Verificações para S1
        if not pd.isna(turno1_saida_real) and not pd.isna(turno1_saida_exp):
            diff = compare_time(turno1_saida_real, turno1_saida_exp)
            if diff > 5:
                irregularities.append({
                    'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                    'Tipo': 'Atraso S1', 'Data': data, 'HorarioPrevisto': turno1_saida_exp, 'HorarioReal': turno1_saida_real,
                    'Diferenca': diff, 'Gravidade': 'MÉDIO', 'Justificativa': f'Saiu {diff:.0f} minutos atrasado na saída do turno matinal',
                    'Registros': registros_str
                })
            elif diff < -5:
                # Apenas registra, não é ofensa se almoço >= 55 min
                intervalo = (turno2_entrada_real - turno1_saida_real).total_seconds() / 60 if not pd.isna(turno2_entrada_real) else None
                if intervalo is None or intervalo >= 55:
                    irregularities.append({
                        'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                        'Tipo': 'Antecipação S1', 'Data': data, 'HorarioPrevisto': turno1_saida_exp, 'HorarioReal': turno1_saida_real,
                        'Diferenca': diff, 'Gravidade': 'MÉDIO', 'Justificativa': f'Saiu {abs(diff):.0f} minutos antes (parâmetro para almoço)',
                        'Registros': registros_str
                    })
       
        # Verificações para E2
        if not pd.isna(turno2_entrada_real) and not pd.isna(turno2_entrada_exp):
            diff = compare_time(turno2_entrada_real, turno2_entrada_exp)
            if diff > 5:
                irregularities.append({
                    'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                    'Tipo': 'Atraso E2', 'Data': data, 'HorarioPrevisto': turno2_entrada_exp, 'HorarioReal': turno2_entrada_real,
                    'Diferenca': diff, 'Gravidade': 'GRAVE', 'Justificativa': f'Chegou {diff:.0f} minutos atrasado na entrada do turno vespertino',
                    'Registros': registros_str
                })
            elif diff < -5:
                intervalo = (turno2_entrada_real - turno1_saida_real).total_seconds() / 60 if not pd.isna(turno1_saida_real) else None
                grav = 'GRAVE' if intervalo and intervalo < 55 else 'MÉDIO'
                if intervalo and intervalo < 55:
                    irregularities.append({
                        'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                        'Tipo': 'Antecipação E2', 'Data': data, 'HorarioPrevisto': turno2_entrada_exp, 'HorarioReal': turno2_entrada_real,
                        'Diferenca': diff, 'Gravidade': grav, 'Justificativa': f'Entrou {abs(diff):.0f} min antes, intervalo de almoço curto ({intervalo:.0f} min)',
                        'Registros': registros_str
                    })
       
        # Verificações para S2
        if not pd.isna(turno2_saida_real) and not pd.isna(turno2_saida_exp):
            diff = compare_time(turno2_saida_real, turno2_saida_exp)
            if diff > 5:
                irregularities.append({
                    'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                    'Tipo': 'Atraso S2', 'Data': data, 'HorarioPrevisto': turno2_saida_exp, 'HorarioReal': turno2_saida_real,
                    'Diferenca': diff, 'Gravidade': 'GRAVE', 'Justificativa': f'Saiu {diff:.0f} minutos atrasado na saída do turno vespertino',
                    'Registros': registros_str
                })
            elif diff < -5:
                irregularities.append({
                    'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                    'Tipo': 'Antecipação S2', 'Data': data, 'HorarioPrevisto': turno2_saida_exp, 'HorarioReal': turno2_saida_real,
                    'Diferenca': diff, 'Gravidade': 'MÉDIO', 'Justificativa': f'Saiu {abs(diff):.0f} minutos antes do horário previsto na saída do turno vespertino',
                    'Registros': registros_str
                })
       
        # Verificações para almoço
        if not pd.isna(turno2_entrada_real) and not pd.isna(turno1_saida_real):
            intervalo = (turno2_entrada_real - turno1_saida_real).total_seconds() / 60
            if intervalo > 65:
                irregularities.append({
                    'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                    'Tipo': 'Almoço Longo', 'Data': data, 'HorarioPrevisto': None, 'HorarioReal': None,
                    'Diferenca': intervalo, 'Gravidade': 'MÉDIO', 'Justificativa': f'Intervalo de almoço com {intervalo:.0f} minutos (padrão: 60 minutos)',
                    'Registros': registros_str
                })
            elif intervalo < 55:
                irregularities.append({
                    'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                    'Tipo': 'Almoço Curto', 'Data': data, 'HorarioPrevisto': None, 'HorarioReal': None,
                    'Diferenca': intervalo, 'Gravidade': 'GRAVE', 'Justificativa': f'Intervalo de almoço com apenas {intervalo:.0f} minutos (mínimo legal: 60 minutos)',
                    'Registros': registros_str
                })
       
        # Verificações para falta
        faltas = []
        if pd.isna(turno1_entrada_real):
            faltas.append('E1')
        if pd.isna(turno1_saida_real):
            faltas.append('S1')
        if pd.isna(turno2_entrada_real):
            faltas.append('E2')
        if pd.isna(turno2_saida_real):
            faltas.append('S2')
        if faltas:
            tipo_falta = 'Falta de Registro - ' + ' e '.join(faltas)
            justificativa_falta = 'Sem registro de ponto em: ' + ', '.join(faltas)
            irregularities.append({
                'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                'Tipo': tipo_falta, 'Data': data, 'HorarioPrevisto': None, 'HorarioReal': None,
                'Diferenca': None, 'Gravidade': 'GRAVE', 'Justificativa': justificativa_falta,
                'Registros': registros_str
            })
       
        # Verificações para múltiplos turnos
        if not pd.isna(turno3_entrada) or not pd.isna(turno4_entrada):
            irregularities.append({
                'Nome': nome, 'NRMatricula': matricula, 'BADGEID': badgeid, 'LocalTrabalho': local, 'Supervisor': supervisor,
                'Tipo': 'Múltiplos Turnos', 'Data': data, 'HorarioPrevisto': None, 'HorarioReal': None,
                'Diferenca': None, 'Gravidade': 'GRAVE', 'Justificativa': 'Registro de múltiplos turnos no mesmo dia',
                'Registros': registros_str
            })
   
    return pd.DataFrame(irregularities)

# Criar abas
def create_sheets(merged_df, irregularities_df, output_path):
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # ABA 1 - RESUMO GERAL
        total_colaboradores = merged_df['NRMatricula'].nunique()
        total_registros = len(merged_df)
        total_irregularidades = len(irregularities_df)
        tipos = irregularities_df['Tipo'].value_counts()
        percentuais = (tipos / total_irregularidades * 100).round(2)
       
        # Horários críticos (simplificado)
        atrasos = irregularities_df[irregularities_df['Tipo'] == 'Atraso']
        entrada_mais_atrasada = atrasos['Diferenca'].max() if not atrasos.empty else None
        saidas_antecipadas = irregularities_df[irregularities_df['Tipo'] == 'Saída Antecipada']
        saida_mais_antecipada = saidas_antecipadas['Diferenca'].min() if not saidas_antecipadas.empty else None
       
        resumo = pd.DataFrame({
            'Métrica': ['Total de Colaboradores', 'Total de Registros', 'Total de Irregularidades', 'Entrada Mais Atrasada (min)', 'Saída Mais Antecipada (min)'],
            'Valor': [total_colaboradores, total_registros, total_irregularidades, entrada_mais_atrasada, saida_mais_antecipada]
        })
        resumo.to_excel(writer, sheet_name='RESUMO GERAL', index=False)
       
        # ABA 2 - ANÁLISE POR REGIONAL
        regional = merged_df.groupby(['BADGEID', 'Supervisor']).agg(
            Total_Registros=('NRMatricula', 'count'),
            Total_Irregularidades=('NRMatricula', lambda x: len(irregularities_df[irregularities_df['NRMatricula'].isin(x)]))
        ).reset_index()
        atrasos_regional = irregularities_df[irregularities_df['Tipo'] == 'Atraso'].groupby(['BADGEID', 'Supervisor']).size()
        regional = regional.set_index(['BADGEID', 'Supervisor'])
        regional['% Atrasos'] = (atrasos_regional / regional['Total_Registros'] * 100).fillna(0)
        regional = regional.reset_index()
        regional.to_excel(writer, sheet_name='ANÁLISE POR REGIONAL', index=False)
       
        # ABA 3 - OFENSORES DETALHADOS
        cols_order = ['Nome', 'NRMatricula', 'BADGEID', 'LocalTrabalho', 'Supervisor', 'Tipo', 'Data', 'HorarioPrevisto', 'HorarioReal', 'Diferenca', 'Gravidade', 'Justificativa', 'Registros']
        irregularities_df = irregularities_df[cols_order]
        irregularities_df.to_excel(writer, sheet_name='OFENSORES DETALHADOS', index=False)
       
        # ABA 4 - COMPARAÇÃO DE PADRÕES
        comparacao = merged_df.groupby(['BADGEID', 'LocalTrabalho']).agg(
            Total_Registros=('NRMatricula', 'count'),
            Total_Irregularidades=('NRMatricula', lambda x: len(irregularities_df[irregularities_df['NRMatricula'].isin(x)]))
        ).reset_index()
        atrasos_comp = irregularities_df[irregularities_df['Tipo'] == 'Atraso'].groupby(['BADGEID', 'LocalTrabalho']).size()
        comparacao = comparacao.set_index(['BADGEID', 'LocalTrabalho'])
        comparacao['% Atrasos'] = (atrasos_comp / comparacao['Total_Registros'] * 100).fillna(0)
        comparacao = comparacao.reset_index()
        comparacao['Ranking'] = comparacao['Total_Irregularidades'].rank(ascending=False)
        comparacao.to_excel(writer, sheet_name='COMPARAÇÃO DE PADRÕES', index=False)
       
        # ABA 5 - TOP 10 IRREGULARIDADES
        top10 = tipos.head(10).reset_index()
        top10.columns = ['Tipo de Irregularidade', 'Contagem']
        top10['Percentual'] = percentuais.head(10).values
        top10['Ranking'] = range(1, len(top10) + 1)
        top10.to_excel(writer, sheet_name='TOP 10 IRREGULARIDADES', index=False)

# Main
def main():
    try:
        base_df, report_df, output_path = load_data()
        base_df, report_df = process_data(base_df, report_df)
        merged_df = merge_data(base_df, report_df)
        irregularities_df = detect_irregularities(merged_df)
        create_sheets(merged_df, irregularities_df, output_path)
        print('Análise concluída. Arquivo salvo em', output_path)
        logging.info('Análise concluída com sucesso')
    except Exception as e:
        logging.error(f'Erro na execução: {e}')
        print(f'Erro: {e}')

if __name__ == '__main__':
    main()
