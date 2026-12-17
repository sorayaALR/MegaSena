# Dashboard web da Mega-Sena

O projeto possui uma versão JavaScript/Node.js com upload manual do arquivo XLSX, uma entrada Streamlit em `app.py` e as funções de análise Python em `mega_dashboard.py`.

## Versão Streamlit

A entrada `app.py` hospeda a interface histórica existente dentro do Streamlit e usa `data/Mega-Sena.xlsx` como base padrão.

Para executar localmente:

```powershell
python -m pip install -r requirements.txt
streamlit run app.py
```

No Streamlit Community Cloud, selecione a branch `main` e use `app.py` como arquivo principal.

## Versão JavaScript

Requisitos: Node.js 18 ou superior.

Na pasta `E:\megaSena`, instale as dependências uma vez:

```powershell
npm install
```

Para executar localmente:

```powershell
npm start
```

Para disponibilizar na rede local:

```powershell
npm run start:network
```

Abra no computador servidor:

```text
http://127.0.0.1:8765/
```

Em outro computador da mesma rede, use o IPv4 do servidor:

```text
http://192.168.68.100:8765/
```

Se o Windows Firewall bloquear o acesso, libere a porta TCP 8765 no perfil Private.

## Atualizar os resultados

1. Abra o dashboard.
2. Selecione o novo arquivo completo `Mega-Sena.xlsx`.
3. Clique em **Enviar e recalcular**.

O servidor valida as linhas, recalcula todas as análises e salva o arquivo recebido em `data/Mega-Sena.xlsx`. A pasta `data/` não é publicada como arquivo estático. No próximo reinício, o arquivo enviado será usado automaticamente.

O formato esperado é o mesmo da base atual: concurso na coluna A, data na coluna B e as seis dezenas nas colunas C:H, com cabeçalho na primeira linha.

## Conteúdo

- frequência histórica completa, taxas por concurso e intervalos de confiança;
- atrasos atuais e maiores intervalos históricos;
- progressão anual das somas, paridade, consecutivos e repetições;
- combinações repetidas de 2, 3, 4, 5 e 6 dezenas;
- tabela por períodos de cinco anos, normalizada por concurso;
- índice experimental e backtest walk-forward;
- aba própria com seis sugestões de jogos;
- gráficos SVG sem dependências externas.

## Segurança

Use a aplicação em rede privada ou atrás de autenticação/reverse proxy antes de expô-la à internet. O upload tem limite de 20 MB e valida as dezenas, mas a biblioteca de leitura XLSX deve ser mantida atualizada e o arquivo recebido deve ser tratado como entrada não confiável.

## Versão Python legada

```powershell
python -m pip install openpyxl
python .\mega_dashboard.py --open
```

O dashboard é descritivo e experimental. Frequência, atraso, coocorrência e repetição histórica não aumentam a probabilidade matemática do próximo sorteio. As sugestões são cenários para exploração, não previsões garantidas.
