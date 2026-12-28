# Cockpit Expedição

Indicadores de expedição e faturamento a partir da transação **ZSD039** do SAP. Site estático, sem dependências, publicado no GitHub Pages.

## Tratamento

| Regra | Valor |
|---|---|
| E-commerce | canal 24 |
| Lojas | canais 32 e 40 |
| Garantia | canal 19 e depósito B416 (Blue Service), em qualquer canal |
| B137 | acompanha o canal do documento |
| B149 | esperado em E-commerce; fora dele, segue o canal do SAP e é sinalizado para validação com o comercial |
| Origem (Lojas) | centro B158 = nacional; B159 e B125 = importado |
| Fora da análise | depósitos DEVT e B145, cliente B125 |
| Transferências | transportadora O PROPRIO, somente na view própria |
| PA | B110, B114, B137, B149, B413 |
| Peças | B130, B412, B416 |
| Canal 22 | definido pelo centro |

Regras em `js/zsd039.js`; indicadores em `js/metrics.js`.

## Atualizar a base

- **Pelo site:** Base & Metodologia → importar o `.xlsx` → publicar.
- **Pelo computador:** `.xlsx` na raiz ou em `data/raw/`, `npm run build:data`, commit de `data/publicado/zsd039.json`.

Os `.xlsx` originais não vão para o repositório. A base publicada não traz código nem nome de cliente.

## Rodar localmente

`npm start` abre em http://localhost:5174 e `npm test` roda os testes (Node 18+).

Ao alterar `js/`, `css/` ou `index.html`, rode `npm run version:stamp` antes do commit: ele carimba a versão nos arquivos, e quem está com o painel aberto recebe o aviso para recarregar.
