# Arquitetura

```text
Navegador → Next.js (UI e proxy de mesma origem) → FastAPI
                                                      ↓
                                             ZIP/OOXML validado
                                                      ↓
                              modelo acadêmico → reconstrução → integridade
                                                      ↓
                                      DOCX → LibreOffice → PDF
                                                      ↓
                                         relatório e downloads
```

O motor atribui um UUID aleatório a cada documento. O cookie HttpOnly contém uma credencial aleatória e o motor guarda seu hash. IDs de documentos de outra sessão retornam 404. O disco temporário contém um diretório com permissões restritas por documento. O limpador usa uma validade configurável e remove arquivos na expiração, na exclusão explícita ou no encerramento quando possível. Use somente um processo do Uvicorn por diretório de dados.

O executor local usa uma thread de trabalho e limita o número total de documentos pendentes ou armazenados. Cada conversão usa um perfil de LibreOffice independente e um grupo de processos encerrado em caso de timeout. O Compose limita memória, CPU, processos e o tamanho do sistema de arquivos temporário. O motor roda sem privilégios e com raiz somente leitura em rede interna.

A leitura usa python-docx para elementos de corpo e lxml para estruturas OOXML. O relatório conta também mídia, tabelas, seções, quebras, listas e referências de notas. A escrita edita o documento original em memória e mescla somente as partes necessárias, preservando partes não editadas. A validação identifica os blocos de origem, compara o conteúdo e as estruturas inline protegidas e autoriza mudanças de ordem somente na reconstrução. O formatador preserva marcações semânticas de texto ao aplicar estilos acadêmicos. Partes preservadas são comparadas byte a byte. Campo de paginação e páginas pré-textuais autorizadas são contabilizados como acréscimos.

A interpretação semântica produz um modelo de blocos, metadados e papéis acadêmicos. O upload devolve os campos identificados naquele arquivo. Antes da fila, a API rejeita conflitos de metadados e informa os campos obrigatórios ausentes. O formato final é recomposto sobre o pacote de origem, com uma projeção que valida as transformações estruturais autorizadas e protege as partes auxiliares. O LibreOffice recalcula o sumário até sua estabilização e exporta o PDF. O motor confronta seus destinos, numeração e entradas com o modelo e grava no campo do DOCX o resultado conferido. O motor reabre esse DOCX, renderiza novamente e valida a mesma paginação antes de disponibilizar os arquivos. O navegador incorpora o PDF via HTTP com suporte a requisições parciais. O relatório mede o tempo do processamento e, no sucesso, informa a quantidade de páginas lidas do PDF final.

Classificação futura pode implementar o protocolo `Classifier`. Armazenamento persistente, filas externas e identidade de conta podem substituir os componentes locais da API sem alterar as regras de formatação.
