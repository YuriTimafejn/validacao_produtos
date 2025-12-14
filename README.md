# Script de Processamento de Inventário

Este script em Python foi projetado para ler um arquivo Excel (`data.xlsx`), consultar um banco de dados SQL Server para enriquecer os dados com informações de produtos e, em seguida, salvar o resultado em um novo arquivo Excel.

## Pré-requisitos

- Python 3.x
- Um driver ODBC para SQL Server instalado (ex: ODBC Driver 17 for SQL Server)

## Instalação

1.  **Clone o repositório ou baixe os arquivos.**

2.  **Crie e ative um ambiente virtual (recomendado):**
    ```bash
    python -m venv venv
    source venv/bin/activate  # No Windows, use `venv\Scripts\activate`
    ```

3.  **Instale as dependências:**
    O script depende de várias bibliotecas Python. Você pode instalá-las a partir do arquivo `libs.txt`:
    ```bash
    pip install -r libs.txt
    ```

## Configuração

1.  **Arquivo de dados:**
    - Certifique-se de que seu arquivo de dados Excel se chama `data.xlsx` e está no mesmo diretório que o script.
    - A planilha a ser lida deve se chamar `Export`.
    - O arquivo deve conter as colunas `Lote`, `Quantidade` e `Data`.

2.  **Variáveis de Ambiente:**
    - Este script carrega as credenciais do banco de dados a partir de um arquivo `.env`.
    - Crie uma cópia do arquivo `.env.example` e renomeie-a para `.env`:
        ```bash
        cp .env.example .env
        ```
    - Abra o arquivo `.env` e preencha as variáveis com suas informações de conexão:
        ```
        DB_USERNAME=seu_usuario
        DB_PASSWORD=sua_senha
        DB_HOST=seu_host
        DB_PORT=sua_porta
        DB_DATABASE=seu_banco_de_dados
        ```

## Execução

Após a instalação e configuração, execute o script a partir do seu terminal:
```bash
python produto.py
```

O script irá processar o arquivo `data.xlsx` e, se tudo ocorrer bem, criará um novo arquivo `data_com_produto.xlsx` com os dados enriquecidos.
