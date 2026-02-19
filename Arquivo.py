import pandas as pd
import win32com.client as win32

# Importar a base de dados
tabela_vendas = pd.read_excel(r'd:\ProjetoPython\RelatorioVendas\Vendas.xlsx')

# Visualizar a base de dados
pd.set_option('display.max_columns', None)
print(tabela_vendas)

# Faturamento por loja
faturamento = tabela_vendas[['ID Loja', 'Valor Final']].groupby('ID Loja').sum() # Soma o valor final de cada loja
print(faturamento)

# Quantidade de produtos vendidos por loja
quantidade = tabela_vendas[['ID Loja', 'Quantidade']].groupby('ID Loja').sum() # soma a quantidade de produtos vendidos por loja
print(quantidade)

print('-' * 50)
# Ticket médio por produto em cada loja
ticket_medio = (faturamento['Valor Final'] / quantidade['Quantidade']).to_frame() # ().to_frame usado para exibir como tabela
ticket_medio = ticket_medio.rename(columns={0: 'Ticket Médio'})
print(ticket_medio)

# Enviar um email com o relatório
outlook = win32.Dispatch('outlook.application') # Conecta com o Outlook do computador
mail = outlook.CreateItem(0) # Cria um email
mail.To = 'Gamper200@hotmail.com' # Para qual email será enviado
mail.Subject = 'Relatório de Vendas por Loja' # Assunto do email
mail.HTMLBody = f'''
<p>Prezados,</p>

<p>Segue o relatório de vendas por cada loja.</p>

<p><h4>Faturamento:</p>
{faturamento.to_html(formatters={'Valor Final': 'R${:,.2f}'.format})}

<p><h4>Quantidade Vendida:</p>
{quantidade.to_html(formatters={'Valor Final': 'R${:,.2f}'.format})}

<p><h4>Ticket Médio dos Produtos em cada Loja:</p>
{ticket_medio.to_html(formatters={'Valor Final': 'R${:,.2f}'.format})}

<p>Qualquer dúvida estou à disposição.</p>

<p>Att...</p>
<p>Bira</p>
''' # Mensagem em HTML no corpo do email

mail.Send() # Para enviar o email
# mail.Display() # Apenas demonstra o email invés de enviar