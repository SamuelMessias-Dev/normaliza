# Verificação

Com o ambiente Python do README e o motor rodando, execute da raiz:

```bash
PYTHONPATH="$PWD/services/document-engine:$PWD" NORMALIZA_TEST_API=http://127.0.0.1:8000 \
  python -m unittest discover -s services/document-engine/tests -v
```

Se estiver usando Compose, passe `NORMALIZA_TEST_API=http://127.0.0.1:3000`. Sem essa variável, apenas o teste de integração com LibreOffice é omitido. Os testes verificam rejeição de entradas inválidas, limite de upload, expiração, isolamento de sessão, tipos de elementos, propriedades reais do DOCX, preservação, paginação, prevenção de duplicidade e conversão.

```bash
python -m playwright install chromium
python scripts/check_browser.py --url http://localhost:3000
```

O teste de navegador envia um DOCX, configura fonte, capa, folha de rosto e sumário, verifica o relatório e o PDF, baixa os dois formatos, exclui a sessão de documento e checa o layout móvel. Passe `--chromium /caminho/para/chromium` para usar um executável existente.

```bash
python scripts/make_samples.py --api http://localhost:3000
(cd apps/web && npm run check && npm run build)
docker compose config --quiet
```

A geração sem `--api` cria apenas os originais. Compare os PDFs pela prévia ou em um leitor de PDF e verifique a ordem da capa, folha de rosto, sumário e seção textual. As saídas sintéticas são versionadas como amostras.

## Resultado da execução inicial

No ambiente Linux x86-64, os 13 testes passaram, incluindo a integração com o LibreOffice. O fluxo Chromium passou com a versão de produção do Next.js e o FastAPI em contêiner. Os sete exemplos foram processados, tiveram a integridade aprovada e os PDFs foram inspecionados visualmente. O exemplo de hierarquia produziu quatro páginas, com sumário na terceira página física e início textual numerado como página 3.

As duas imagens Docker foram construídas e a configuração do Compose foi validada. O daemon Cloud usa armazenamento VFS e ficou sem espaço ao criar ambos os contêineres simultaneamente. Para a verificação funcional, o motor rodou em contêiner e o frontend em modo standalone. A execução em Apple Silicon permanece pendente.

## Regressão de metadados, estrutura e paginação

`test_reconstruction.py` usa documentos sintéticos. Ele verifica isolamento de dois arquivos na mesma sessão, rejeição de metadados conflitantes, extração de capa, substituição do sumário, seções progressivas, tabela, citações, referências e coerência dos números no DOCX e PDF. O motor reabre o DOCX com o sumário preenchido e confere novamente suas páginas antes da exportação.

O caso informado foi executado separadamente com o anexo original. O PDF final possui 11 páginas conferidas visualmente. O início textual fica na página física 6, com número 5. O sumário repete esse valor, lista as três subseções e aponta as referências na página numerada 10.
