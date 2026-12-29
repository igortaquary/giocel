# Busca de Produtos

Aplicação web em Streamlit para pesquisar produtos em arquivos `.xlsx` protegidos por senha de abertura.

## Executar localmente

Requer Python 3.10 ou superior.

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py
```

A aplicação abrirá no navegador, normalmente em `http://localhost:8501`.

## Publicar para compartilhar com colegas

Uma opção simples é o Streamlit Community Cloud:

1. Crie um repositório GitHub e envie `app.py` e `requirements.txt`.
2. Acesse https://share.streamlit.io/ e entre com sua conta GitHub.
3. Crie um app selecionando o repositório e o arquivo `app.py`.
4. Publique e compartilhe o endereço gerado.

Consulte as condições e limites atuais do serviço antes de usar com dados confidenciais.

## Como usar

1. Envie um arquivo `.xlsx` protegido por senha de abertura.
2. Digite a senha.
3. Selecione a aba, a linha do cabeçalho e as colunas de descrição e código.
4. Cole um produto por linha.
5. Ajuste a similaridade mínima e clique em **Buscar produtos**.
6. Confira os resultados e exporte para Excel.

## Privacidade e segurança

- A senha não é gravada em arquivo pelo aplicativo.
- O processamento é feito em memória durante a sessão.
- Ao hospedar em um serviço externo, o arquivo trafega e é processado na infraestrutura desse serviço. Não use planilhas confidenciais sem avaliar os controles, políticas de retenção e acesso do provedor.
- Para uso empresarial com dados sensíveis, prefira hospedagem controlada pela organização, autenticação, isolamento por usuário e política de exclusão de arquivos.

## Limitações do MVP

- Suporta `.xlsx` criptografado com senha de abertura; não foi projetado para `.xls`, `.xlsm` ou arquivos corrompidos.
- A busca usa similaridade textual (RapidFuzz), não IA generativa. Ela lida com variações de escrita, abreviações e palavras em comum, mas pode não entender sinônimos ou equivalências conceituais.
- Os percentuais são pontuações de similaridade, não probabilidades estatísticas.
- Confira manualmente correspondências de baixa confiança antes de usar os códigos em processos oficiais.
