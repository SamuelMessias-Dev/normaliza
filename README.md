# Normaliza

Prova de conceito de normalização acadêmica com upload DOCX, dados acadêmicos opcionais, relatório, prévia e downloads DOCX/PDF. O processo conserva o texto original e registra decisões e pendências de revisão.

## Executar com Docker Compose

Instale o Docker Desktop ou o Docker Engine com Compose v2. Use o Docker Desktop para Apple Silicon em um Mac M1. As imagens são multiarch e o Compose usa a arquitetura nativa. A aplicação limita o motor a 768 MB, o frontend a 384 MB e executa uma conversão por vez.

```bash
cp .env.example .env
docker compose up --build
```

Abra **http://localhost:3000**. A API é acessada pela aplicação em **http://localhost:3000/api/v1/profiles** e o motor fica na rede interna. Para verificar a saúde do motor dentro do Compose:

```bash
docker compose exec engine python -c "import urllib.request; print(urllib.request.urlopen('http://127.0.0.1:8000/health').read().decode())"
```

Para o primeiro teste, envie `samples/originais/02-hierarquia.docx`. Clique em **Iniciar normalização**, escolha uma fonte, marque **Gerar sumário** e clique em **Formatar documento**. O resultado apresenta o PDF, a quantidade de páginas, as alterações e os arquivos para baixar. Capa e folha de rosto exigem autoria, título, cidade e ano.

```bash
docker compose down
```

## Executar sem Docker

Instale Python 3.12, Node.js 22 ou superior, npm e LibreOffice Writer. Em Debian, instale também `python3-uno` para atualização do sumário no PDF. No macOS o executável do LibreOffice fica normalmente em `/Applications/LibreOffice.app/Contents/MacOS/soffice`. O Compose inclui UNO e é a opção para verificar o sumário renderizado no Mac.

Na raiz:

```bash
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r services/document-engine/requirements-dev.txt
# Se o LibreOffice não estiver no PATH, configure SOFFICE_BIN antes de iniciar.
PYTHONPATH="$PWD/services/document-engine" uvicorn app.api:app --port 8000 --no-access-log
```

Em outro terminal:

```bash
cd apps/web
npm ci
npm run dev
```

Interface em **http://localhost:3000**, saúde do motor em **http://localhost:8000/health** e OpenAPI em **http://localhost:8000/docs**. Para configurar o backend, exporte as variáveis listadas em `.env.example` no terminal que roda o Uvicorn. O Next.js aceita `ENGINE_ORIGIN` para endereçar o motor. Use `COOKIE_SECURE=true` somente com HTTPS. A execução nativa é para desenvolvimento local.

## Projeto

| Caminho | Conteúdo |
| --- | --- |
| `apps/web/` | Next.js App Router, TypeScript, Tailwind CSS e Lucide |
| `services/document-engine/app/` | FastAPI, classificação determinística, edição OOXML, integridade e exportação |
| `services/document-engine/tests/` | Testes unitários e de integração |
| `config/rules/` | Perfil acadêmico versionado |
| `samples/originais/` e `samples/processados/` | Sete exemplos sintéticos e suas saídas |
| `scripts/` | Geração de exemplos e teste de navegador |
| `docs/` | [Requisitos](docs/PRD.md), [arquitetura](docs/ARCHITECTURE.md), [regras](docs/ABNT_RULES.md), [API](docs/API.md), [testes](docs/TESTING.md), [decisões](docs/DECISIONS.md) e [evolução](docs/ROADMAP.md) |

Os arquivos expiram em uma hora por padrão e são removidos ao iniciar outro documento pela interface. O perfil aplica convenções gerais e a cobertura depende da estrutura do documento. Consulte as pendências do relatório antes de entregar um trabalho.
