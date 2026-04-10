# Automa-o-com-Python-para-Otimiza-o-de-Tempo
Este projeto tem como objetivo explorar o uso de Python para automação de tarefas repetitivas, aumentando a produtividade e reduzindo erros operacionais.

Projeto: Automação de Relatórios com Python
Objetivo

Automatizar a leitura, tratamento e geração de relatórios em Excel, reduzindo tempo manual e aumentando a eficiência.

Cenário (bem real para colocar no GitHub)

Você recebe uma planilha com dados brutos e precisa:

Limpar dados
Gerar métricas
Criar um relatório final organizado
Estrutura do Projeto
automacao-relatorios-python
 ┣ dados_entrada.xlsx
 ┣ relatorio_final.xlsx
 ┣ automacao.py
 ┗ README.md
Instalação
No terminal:

pip install pandas openpyxl
Exemplo de Dados (dados_entrada.xlsx)

Crie uma planilha com essas colunas:

Cliente	Produto	Valor	Status
Ana	Seguro	100	Pago
João	Empréstimo	200	Pendente
Maria	Seguro	150	Pago
Carlos	Cartão	300	Pendente
Código Python (automacao.py)
import pandas as pd

# 1. Ler planilha
df = pd.read_excel("dados_entrada.xlsx")

# 2. Limpeza de dados
df = df.dropna()  # remove valores vazios

# 3. Criar coluna de status financeiro
df["Status_Financeiro"] = df["Status"].apply(
    lambda x: "Recebido" if x == "Pago" else "A Receber"
)

# 4. Calcular métricas
total_vendas = df["Valor"].sum()
total_recebido = df[df["Status"] == "Pago"]["Valor"].sum()
total_pendente = df[df["Status"] == "Pendente"]["Valor"].sum()

# 5. Criar resumo
resumo = pd.DataFrame({
    "Métrica": ["Total de Vendas", "Total Recebido", "Total Pendente"],
    "Valor": [total_vendas, total_recebido, total_pendente]
})

# 6. Salvar relatório em Excel
with pd.ExcelWriter("relatorio_final.xlsx", engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Dados Tratados", index=False)
    resumo.to_excel(writer, sheet_name="Resumo", index=False)

print("Relatório gerado com sucesso!")
O que esse projeto faz

✔ Lê dados automaticamente
✔ Limpa informações
✔ Classifica pagamentos
✔ Gera métricas importantes
✔ Cria um relatório final em Excel

Diferencial para seu portfólio

No README, você pode colocar:

Antes x Depois
Antes: 30 minutos manual
Depois: 5 segundos com Python
Descrição pronta para GitHub

"Projeto de automação de relatórios em Excel utilizando Python. O script realiza leitura, tratamento de dados e geração de métricas automaticamente, reduzindo tempo operacional e aumentando a eficiência do processo."

Próximo nível (se quiser evoluir depois)

Você pode melhorar esse projeto com:

Gráficos automáticos
Dashboard com Power BI
Envio automático por e-mail
Interface simples (Streamlit)
