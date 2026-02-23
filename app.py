import streamlit as st
import pandas as pd
import numpy as np
import io 


st.set_page_config(page_title="Cálculo Polinomial", layout="wide")
st.title("Calculadora de Coeficientes de Eficiência")
st.write("Faça o upload da planilha (formato .xlsx) para iniciar os cálculos.")

arquivo_carregado = st.file_uploader("", type=["xlsx"])

if arquivo_carregado is not None:
    
    with st.spinner('Lendo arquivo e calculando os coeficientes... Isso pode levar um tempinho!'):
        
        
        df = pd.read_excel(arquivo_carregado, skiprows=3).head(247)
        df.columns = df.columns.str.strip()

        df_renomeado = df.rename(columns={
            'Número de etapas biológicas de tratamento': 'n_etapas',
            'Ef- Eficiência monitorada da planta': 'ef_monitorada_palnta',
            'E1 - Eficiência típica Etapa 1': 'ef_1',
            'E2 - Eficiência típica Etapa 2': 'ef_2',
            'E3 - Eficiência típica Etapa 3': 'ef_3',
            'E4 - Eficiência típica Etapa 4': 'ef_4'
        })

        
        df_2_processos = df_renomeado[df_renomeado['n_etapas'] == 2].copy()
        df_3_processos = df_renomeado[df_renomeado['n_etapas'] == 3].copy()
        df_4_processos = df_renomeado[df_renomeado['n_etapas'] == 4].copy()

        
        dict_2 = {}
        for index, row in df_2_processos.iterrows():
            empreendimento = row['Empreendimento'] 
            eficiencia_global_aproximada = round(row['ef_monitorada_palnta'], 3)
            eficiencia_parcial_1 = row['ef_1']
            eficiencia_parcial_2 = row['ef_2']
            
            for i in np.arange(0.100, 3.0, 0.0001):
                eficiencia_global_chute = 1 - (1 - eficiencia_parcial_1 * i) * (1 - eficiencia_parcial_2 * i)
                if (eficiencia_global_aproximada - 0.002) <= eficiencia_global_chute <= (eficiencia_global_aproximada + 0.002):
                    dict_2[empreendimento] = i
                    break 
        processos_2_final = pd.DataFrame(list(dict_2.items()), columns=['Empreendimento', 'coeficientes'])

        
        dict_3 = {}
        for index, row in df_3_processos.iterrows():
            empreendimento = row['Empreendimento']
            eficiencia_global_aproximada = round(row['ef_monitorada_palnta'], 3)
            eficiencia_parcial_1 = row['ef_1']
            eficiencia_parcial_2 = row['ef_2']
            eficiencia_parcial_3 = row['ef_3']
            
            for i in np.arange(0.100, 3.0, 0.0001):
                eficiencia_global_chute = 1 - (1 - eficiencia_parcial_1 * i) * (1 - eficiencia_parcial_2 * i) * (1 - eficiencia_parcial_3 * i)
                if (eficiencia_global_aproximada - 0.002) <= eficiencia_global_chute <= (eficiencia_global_aproximada + 0.002):
                    dict_3[empreendimento] = i
                    break
        processos_3_final = pd.DataFrame(list(dict_3.items()), columns=['Empreendimento', 'coeficientes'])

        
        dict_4 = {}
        for index, row in df_4_processos.iterrows():
            empreendimento = row['Empreendimento']
            eficiencia_global_aproximada = round(row['ef_monitorada_palnta'], 3)
            eficiencia_parcial_1 = row['ef_1']
            eficiencia_parcial_2 = row['ef_2']
            eficiencia_parcial_3 = row['ef_3']
            eficiencia_parcial_4 = row['ef_4']
            
            for i in np.arange(0.100, 3.0, 0.0001):
                eficiencia_global_chute = 1 - (1 - eficiencia_parcial_1 * i) * (1 - eficiencia_parcial_2 * i) * (1 - eficiencia_parcial_3 * i) * (1 - eficiencia_parcial_4 * i)
                if (eficiencia_global_aproximada - 0.002) <= eficiencia_global_chute <= (eficiencia_global_aproximada + 0.002):
                    dict_4[empreendimento] = i
                    break
        processos_4_final = pd.DataFrame(list(dict_4.items()), columns=['Empreendimento', 'coeficientes'])

       
        tabela_unificada = pd.concat([processos_2_final, processos_3_final, processos_4_final], ignore_index=True)

    
    st.success("Cálculos finalizados com sucesso!")

    def criar_excel(dataframe):
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            dataframe.to_excel(writer, index=False)
        return buffer.getvalue()

    st.write("### Resultados Individuais")
    col1, col2, col3 = st.columns(3)

    with col1:
        st.write("2 Processos")
        st.dataframe(processos_2_final)
        st.download_button(
            label="Baixar Excel (2 Processos)",
            data=criar_excel(processos_2_final),
            file_name="coeficientes_2_processos.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    with col2:
        st.write("3 Processos")
        st.dataframe(processos_3_final)
        st.download_button(
            label="Baixar Excel (3 Processos)",
            data=criar_excel(processos_3_final),
            file_name="coeficientes_3_processos.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    with col3:
        st.write("4 Processos")
        st.dataframe(processos_4_final)
        st.download_button(
            label="Baixar Excel (4 Processos)",
            data=criar_excel(processos_4_final),
            file_name="coeficientes_4_processos.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    st.divider() 

    
    st.write("### Resultado Unificado (Todos os Processos)")
    st.dataframe(tabela_unificada, use_container_width=True) 

    
    st.download_button(
        label="Baixar Excel Completo",
        data=criar_excel(tabela_unificada),
        file_name="coeficientes_todos_processos.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )