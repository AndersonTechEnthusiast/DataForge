# DataForge — Scraper de Preços e Relatório

> Um pequeno motor que vasculha lojas, encontra preços e monta relatórios. Rápido, direto, com estética e alma.

---

## Visão geral

**DataForge** é um script Python que automatiza buscas por um produto em várias lojas on-line (Amazon, Mercado Livre, Americanas, Magazine Luiza, Kabum), coleta `produto`, `preço`, `avaliação` e `link`, organiza tudo em uma planilha Excel e adiciona um resumo com os itens de **menor preço** e **maior avaliação**.

> Projeto pensado para quem prefere fazer ciência dos dados em vez de perder tempo no navegador.

---

## Conteúdo do repositório

* `index.py` — script principal (interface CLI + scraping + geração de Excel).
* `/mnt/data/teste.txt` — **arquivo de exemplo** com a extração já realizada. [Abra o arquivo](/mnt/data/teste.txt)
* `relatorios/` — pasta onde os relatórios `.xlsx` serão salvos (criada automaticamente pelo script).

---

## Requisitos

* Python 3.8+
* Google Chrome (ou Chromium)
* Drivers e libs (instale com pip):

```bash
pip install selenium webdriver-manager tqdm openpyxl colorama pyfiglet
```

> Dica: rode em um virtualenv para manter o ambiente limpo.

---

## Execução — passo a passo mínimo

1. Clone este repositório.
2. Ajuste `produto` (entrada interativa) quando o script pedir.
3. Execute:

```bash
python index.py
```

O script vai criar uma pasta com o nome que você fornecer e dentro dela salvará um arquivo `relatorio-<nome>.xlsx` com todos os resultados.

---

## O que o script faz (resumido)

1. Pergunta seu nome, gênero e nome da pasta.
2. Recebe o produto a ser pesquisado.
3. Abre o Chrome via Selenium, faz buscas em várias lojas e captura os elementos relevantes usando seletores CSS.
4. Junta tudo em `lista` (uma lista de dicionários): `{ 'Loja', 'produto', 'preco', 'avaliacao', 'link' }`.
5. Gera um Excel (`openpyxl`) com os dados.
6. Calcula **menor preço** e **maior avaliação** (normalizando strings de preço/avaliação) e adiciona o resumo no final do Excel.

---

## Observações importantes

* **Normalização de preços**: o script remove `R$`, espaços e pontos de milhar, troca `,` por `.` antes de converter para `float`.
* **Valores inválidos** são ignorados nas agregações (ex.: "Não Disponivél").
* **Pastas**: o script cria a pasta informada (`os.makedirs(pasta, exist_ok=True)`) — não tenta salvar em pastas inexistentes sem criá-las.
* **Restrições**: scraping em massa pode ativar proteções (CAPTCHA) — use com responsabilidade.

---

## Debug rápido

* Se o Excel não salvar: verifique se a pasta existe (o script deveria criar), e se você tem permissões de gravação.
* Se aparecer `ValueError` ao converter preços: abra `/mnt/data/teste.txt` e verifique formatos inesperados.
* Para inspecionar o raw extraído, abra o arquivo `/mnt/data/teste.txt`.

---

## Como contribuir

1. Abra uma *issue* descrevendo o problema ou a melhoria.
2. Faça um fork, crie uma branch, implemente e abra um *pull request*.

Sugestões úteis:

* Centralizar a normalização em funções reutilizáveis.
* Usar `pandas` para manipulações tabulares mais robustas e escrita/append em Excel.
* Implementar logging em vez de `print` para produção.

---

## Licença

Este projeto está aberto — adapte, melhore e compartilhe. Sinta-se à vontade para citar a fonte.

---

Se quiser, transformo este README em um `README.md` com badges, GIF de demo e um exemplo de `requirements.txt`. Quer que eu gere também?
