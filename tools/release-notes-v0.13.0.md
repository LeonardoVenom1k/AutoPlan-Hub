## AutoPlan Hub v0.13.0

### Novidades

- Abre as páginas do Chrome na ordem Outlook, Teams, WhatsApp, Maxtrack GO, Zendesk e ChatGPT.
- Permite cadastrar links personalizados no Ambiente de Trabalho.
- Adiciona a tela **Lembretes do dia** para acompanhar atendimentos MT/MS destacados em amarelo.
- Permite marcar cada atendimento como **Já cobrado**, **Cancelado**, **Pendente** ou removê-lo da agenda local.
- Converte o horário local MT/MS para Brasília e avisa 30 minutos antes. Exemplo: 09:30 MT/MS corresponde a 10:30 Brasília, com aviso às 10:00.
- Durante a limpeza, consulta a planilha Google e acrescenta somente as ordens sem placa do dia.

### Correções e segurança

- Evita sobrescrever planilhas limpas existentes, criando nomes como `(2)` e `(3)`.
- Informa no card final quando o nome solicitado já existia.
- Preserva localmente as marcações de cobrança e cancelamento.
- Mantém a consulta da planilha Google em modo somente leitura.

### Validação

- 60 testes automatizados e 3 subtestes aprovados.
- Executável iniciado e validado antes da publicação.
- Documentação Word revisada e atualizada.
