📊 Filtrador de Excel por Nome de ADM

Este script em Python permite filtrar dados de um arquivo Excel por uma lista de nomes (como instituições ou clientes) e gerar arquivos individuais para cada nome encontrado.

🚀 Funcionalidades

Lê uma planilha Excel existente.

Filtra os dados por uma lista de nomes específicos.

Cria arquivos Excel separados para cada nome.

Garante que nomes de arquivos sejam válidos para o Windows.

Cria automaticamente a pasta de saída caso não exista.

🛠 Requisitos

Python 3.8+

Bibliotecas:

pip install pandas openpyxl

📁 Como funciona

Defina o caminho do arquivo Excel:

excel = r'C:\Caminho\Para\Seu\Arquivo.xlsx'
sheet = 'Sheet1'


Defina a lista de nomes a filtrar:

names = ["Nome1", "Nome2", "Nome3", "..."]


Defina a pasta de saída (será criada automaticamente):

pasta = "Filtrados"


Execute o script. Para cada nome da lista, será gerado um arquivo Excel com os registros correspondentes.

▶️ Como executar
python separa_excel_.py


O script exibirá mensagens informando se encontrou registros para cada nome e os arquivos criados.
