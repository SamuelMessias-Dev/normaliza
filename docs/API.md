# Contratos da API

Prefixo `/api/v1`. Em Docker, use a origem do frontend. Em execução nativa, a documentação OpenAPI está em `http://localhost:8000/docs`. O upload emite o cookie `normaliza_session`. Envie esse cookie nas demais operações do documento.

| Método e caminho | Entrada | Sucesso |
| --- | --- | --- |
| GET `/health` no motor | — | 200, `{"status":"ok"}` |
| GET `/api/v1/profiles` | — | 200, lista de perfis, fontes e limite de upload |
| POST `/api/v1/documents` | multipart, campo `file` | 201, identificador, estado e metadados do DOCX |
| POST `/api/v1/documents/{id}/normalize` | JSON de opções | 202, estado enfileirado |
| GET `/api/v1/documents/{id}/status` | — | 200, estado atual |
| GET `/api/v1/documents/{id}/report` | — | 200, relatório terminal |
| GET `/api/v1/documents/{id}/preview` | Range opcional | PDF inline |
| GET `/api/v1/documents/{id}/download/docx` | — | DOCX anexado |
| GET `/api/v1/documents/{id}/download/pdf` | — | PDF anexado |
| DELETE `/api/v1/documents/{id}` | — | 204 |

O JSON aceita `font`, `institution`, `course`, `authors`, `title`, `subtitle`, `discipline`, `professor`, `city`, `year`, `nature`, `cover`, `title_page`, `toc`, `keep_existing` e `layout`. Use um ano com quatro dígitos. Os perfis de paginação usam `layout` igual a `completo` ou `compacto`. `keep_existing` é aceito para compatibilidade com clientes anteriores. Dados detectados no DOCX têm precedência e conflitos retornam 422 antes da fila.

O processamento usa os estados `uploaded`, `queued`, `validating`, `classifying`, `formatting`, `verifying`, `exporting`, `completed`, `failed`. O progresso é consultado por polling e etapas rápidas podem ocorrer entre duas consultas. O relatório terminal inclui `changes`, `elements`, `classifications`, `warnings`, `pending`, `limitations`, `integrity`, `pagination`, `pages` e `elapsed_seconds`.

Erros incluem `detail` e, na validação de opções, `errors` por campo. O código 404 indica documento indisponível ou de outra sessão. O motor retorna 409 em conflito de estado, 413 quando o arquivo excede o limite, 415 se a extensão for recusada, 422 em erro de validação e 429 quando a capacidade local estiver ocupada.
