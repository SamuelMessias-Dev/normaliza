# Instruções para desenvolvimento

- Preserve o conteúdo intelectual. Edite uma cópia do pacote DOCX e bloqueie a exportação quando a verificação de integridade falhar.
- Mantenha conteúdo de trabalhos, nomes de arquivo e credenciais fora dos logs. Use somente dados sintéticos nos testes.
- Separe classificação, formatação, validação, exportação e acesso temporário. Adicione provedores de classificação pelo contrato em `app/classifier.py`.
- Versione alterações em `config/rules/`. Documente a fonte, a edição e o alcance de qualquer regra normativa. Registre convenções e lacunas de forma explícita.
- Execute os testes de propriedades DOCX e, ao alterar o conversor, o fluxo real com LibreOffice. Veja `docs/TESTING.md`.
- Mantenha a interface em português brasileiro e a execução local sem serviços pagos.
