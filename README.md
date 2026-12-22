# Dashboard de produtividade

Mostra a produção das equipes HFC e GPON a partir das listas do SharePoint, com filtros por projetista, UF, cidade, mês e ano. O segundo site, de comparação SGD x Projeto, fica em `USER-Treinamentos-EquipeInterligao/` e tem README próprio.

## Rodar no computador

Requer Node.js 18 ou mais novo.

1. Copie `.env.example` para `.env` e preencha `TENANT_ID`, `CLIENT_ID` e `CLIENT_SECRET`.
2. Rode `npm install` e depois `npm start`.
3. Abra `http://localhost:3000/?token=SEU_TOKEN`. O token é o da coluna `Token` da lista `Colaborador`.

`npm test` confere os cálculos.

## Quem vê o quê

O Power Apps abre o site com `?token=...`. O servidor procura esse token na lista `Colaborador`:

- Perfil `ADMIN`: vê tudo, e o botão Atualizar também publica `DashboardSnapshots/Resumo.png` no SharePoint.
- Qualquer outro perfil: vê apenas a própria produção.

Sem token válido, a API não devolve nenhum dado.

## Setores e atividades

Ficam em `config.json`. Cada atividade informa `url`, `listName` e, em `fields`, os nomes internos das colunas (`Data_x0020_Conclusao`, por exemplo). `weightSource` é opcional e aponta a lista de pesos por cidade. Nunca coloque credenciais nesse arquivo.

## Publicar no Render

- Comandos: `npm install` e `npm start`.
- Variáveis: `TENANT_ID`, `CLIENT_ID`, `CLIENT_SECRET`.
- `ALLOWED_ORIGINS`: endereço do Netlify, se o site estático ficar lá. Nesse caso publique a pasta `public/`.
- Servidor e site precisam ser publicados juntos: esta versão do site usa rotas novas.

Se existir a variável `APP_CONFIG` ou `SHAREPOINT_SITES`, a lista `sites` dela tem prioridade sobre o `config.json`.

Permissão no Microsoft Entra ID: leitura das listas e escrita na biblioteca onde fica o `Resumo.png`. Prefira `Sites.Selected` com acesso só aos sites usados, em vez de `Sites.FullControl.All`.

## Atualização dos dados

Os dados ficam guardados na memória e na pasta `.cache/`. Depois de `CACHE_TTL_SECONDS` (300 por padrão), a próxima visita recebe os dados guardados na hora e dispara uma leitura nova em segundo plano. Se o SharePoint falhar, os últimos dados bons continuam na tela.

Outras variáveis: `CACHE_MAX_ITEMS`, `CACHE_WARMUP_ENABLED`, `CACHE_DIRECTORY` (use um disco persistente do Render para o cache sobreviver às publicações) e `RATE_LIMIT_MAX_REQUESTS`.

## Rotas

| Rota | Acesso |
| --- | --- |
| `GET /api/health` | livre |
| `GET /api/auth/user`, `/api/config`, `/api/dashboard`, `/api/summary` | usuário |
| `POST /api/reports/summary-snapshot` | ADMIN |
| `GET /api/auth/users`, `GET /api/cache/stats`, `POST /api/cache/clear`, `POST /api/cache/refresh` | ADMIN |

O token vai no cabeçalho `X-User-Token`.

## Arquivos

- `public/metrics.js`: todas as regras de cálculo, usadas pelo servidor e pelo navegador.
- `lib/`: leitura do SharePoint, cache, usuários e configuração.
- `public/app.js`, `public/exports.js`, `public/styles.css`: a tela.
