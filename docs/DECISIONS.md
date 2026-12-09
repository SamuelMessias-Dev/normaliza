# Decisões técnicas

1. Monorepo com Next.js e FastAPI. O navegador usa um proxy de mesma origem no Next.js.
2. O processamento copia o pacote DOCX e modifica o XML das partes necessárias. As demais partes são preservadas byte a byte. A validação ocorre antes da conversão.
3. Jobs locais com um trabalhador, concessão temporária por cookie e conversão isolada em processo com perfil privado. O Compose limita recursos e usa o sistema de arquivos raiz somente para leitura.
4. O perfil JSON declara convenções ajustáveis. Heurísticas conservadoras sinalizam ambiguidade e preservam o elemento.
5. A prova de conceito mantém a ordem das referências e preserva elementos existentes por padrão. A opção de desmarcar a proteção permite reformatar partes identificáveis, sem exclusão.
6. A interface usa componentes React com Tailwind e Lucide, com CSS próprio para a identidade inicial. O visualizador PDF nativo do navegador recebe o PDF exportado pela API.
