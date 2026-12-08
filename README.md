# AutoPlan Hub

![Ícone do AutoPlan Hub](assets/autoplan-hub-icon.png)

Central local de automações para rotinas operacionais no Windows.

- **Versão:** 0.13.0
- **Desenvolvido por:** Leonardo Aguiar
- **Repositório:** [github.com/LeonardoVenom1k/AutoPlan-Hub](https://github.com/LeonardoVenom1k/AutoPlan-Hub)

[![Baixar versão mais recente](https://img.shields.io/badge/Baixar-versão%20mais%20recente-0A66C2?style=for-the-badge&logo=github)](https://github.com/LeonardoVenom1k/AutoPlan-Hub/releases/latest)

## Download

Baixe o instalador portátil na página de [Releases do AutoPlan Hub](https://github.com/LeonardoVenom1k/AutoPlan-Hub/releases). Em cada versão publicada, consulte as alterações e baixe o arquivo `AutoPlan-Hub-vX.Y.Z.exe` na seção **Assets**.

> O Windows pode exibir um aviso do SmartScreen porque o executável ainda não possui assinatura digital comercial. Confirme que o arquivo veio deste repositório antes de executá-lo.

## Funcionalidades

### Ambiente de trabalho

- Abre WhatsApp, Outlook e Teams no aplicativo Desktop ou no Chrome.
- No Chrome, abre as páginas na ordem: Outlook, Teams, WhatsApp, Maxtrack GO, Zendesk e ChatGPT.
- Permite cadastrar links personalizados, que são abertos depois das ferramentas padrão.
- Abre Maxtrack GO, Zendesk, ChatGPT, Downloads e Bloco de Notas conforme a configuração salva.
- Pode iniciar com o Windows e permanecer na bandeja.
- A abertura automática das ferramentas é uma escolha separada e só fica disponível quando a inicialização com o Windows está ativa.
- O executável usado na inicialização é mantido em `%LOCALAPPDATA%\Programs\AutoPlan Hub`.
- O menu pode ser fechado ou minimizado para a bandeja e restaurado pelo ícone do AutoPlan Hub.

### Consolidador de Planilha Mãe

- Cria ou atualiza a Planilha Mãe sem alterar as abas diárias já existentes.
- Compara planilhas diárias e o relatório final pelo ID do contrato.
- Atualiza etapa, status, horários, motivos e informações somente em `Inconformidades`.
- Mantém explicações úteis das planilhas diárias e prioriza motivos do relatório final.
- Cria o Painel depois de `Inconformidades`, com filtros e detalhamento por duplo clique.
- Cria um backup antes de atualizar uma Planilha Mãe existente.

### Gerador de Planilha Rank

- Usa a Planilha Mãe e o relatório final mais recente.
- Gera Rank The Best, Rank Ugly, No Show e painéis de inconformidades, veículo indisponível e supervisão.
- Cria Tabelas Dinâmicas nativas do Excel, filtros e detalhamento por duplo clique.
- Usa um cadastro local de vínculos entre técnicos, prestadores e supervisão.
- O cadastro pode ser importado de um JSON ou de uma Planilha Rank existente e depois baixado para backup.
- O arquivo ativo fica em `%LOCALAPPDATA%\AutoPlan Hub\mapeamento_supervisao.json`.
- Registros sem vínculo confiável permanecem como `Não mapeado` para revisão humana.

### Limpeza de planilhas diárias

- O modelo Logística está disponível; Raízen e SPTrans permanecem bloqueados.
- Mantém todos os registros e cria um novo arquivo, sem sobrescrever o original.
- Ordena por Data Início, congela o cabeçalho e aplica cores, bordas, datas e filtros.
- A visualização inicial mostra o dia atual e oculta SPTrans sem excluir as linhas.
- O cadastro de técnicos e prestadores MS pode ser editado, importado e baixado em JSON.
- O cadastro ativo fica em `%LOCALAPPDATA%\AutoPlan Hub\limpeza_planilhas.json`.
- Nunca substitui uma planilha existente: usa automaticamente `(2)`, `(3)` e assim por diante, com aviso no card final.

### Lembretes operacionais

- Registra os atendimentos amarelos encontrados durante a limpeza da planilha diária.
- Mostra um card com som aproximadamente 30 minutos antes do atendimento, informando horário, cliente, técnico e origem.
- O botão **Lembretes do dia** abre uma tabela com os MT/MS amarelos reconhecidos na limpeza da data atual.
- O horário amarelo da planilha é tratado como local de MT/MS. O sistema soma uma hora para mostrar Brasília e avisa 30 minutos antes nesse horário.
- Na tabela, cada atendimento pode ser marcado como **Já cobrado**, **Cancelado**, voltar para **Pendente** ou ser removido.
- Itens cobrados, cancelados ou removidos deixam de gerar avisos; a situação é preservada localmente.
- Não envia mensagens nem realiza cobranças automaticamente.
- Funciona enquanto o AutoPlan Hub estiver aberto ou minimizado na bandeja do Windows.

### Ordens sem placa

- Durante a limpeza, consulta em modo somente leitura a planilha Google configurada pelo usuário.
- Acrescenta à planilha limpa somente as ordens sem placa do dia da execução.
- Preenche data, horário, cliente, técnico e observações disponíveis, sem criar lembretes para essas ordens.
- Se uma ordem já estiver na planilha de origem, ela não é duplicada.

### Interface e avisos

- A abertura normal mostra a logo suavemente antes do menu.
- As janelas são centralizadas na área útil do monitor em uso.
- Conclusões são apresentadas em cards próprios, sem o som padrão das caixas do Windows.
- O novo som da pasta `sounds` é reproduzido ao concluir as automações.
- A Planilha Mãe, a Rank e a limpeza sempre lembram o usuário de revisar o resultado antes da entrega.
- O botão `?` abre a ajuda e a documentação local atualizada.

## Atualizações

- O programa verifica novas versões ao abrir e a cada hora.
- Verde indica versão atual; vermelho permite baixar uma versão mais recente.
- O download é validado por SHA-256 antes da substituição do executável.
- A versão 0.13.0 adiciona links personalizados, ordem operacional das abas, painel de cobranças MT/MS e inclusão das ordens sem placa na limpeza.

## Instalação e execução

Requisitos: Windows, Python 3.12 ou compatível e Microsoft Excel instalado.

```powershell
python -m pip install -r requirements.txt
python main.py
```

Para gerar o executável:

```powershell
powershell -ExecutionPolicy Bypass -File tools/build_executable.ps1
```

## Estrutura principal

```text
automacoes/
├── ajuda/                 # documentação local e central de ajuda
├── ambiente_trabalho/     # ferramentas, preferências e início com o Windows
├── limpeza_planilhas/     # limpeza de Logística e cadastro MS
├── planilha_mae/          # consolidação, comparação e Painel
└── planilha_rank/         # rankings, painéis e vínculos de supervisão
atualizacao/               # verificação e instalação de novas versões
assets/                    # ícones do aplicativo
sounds/                    # som de conclusão
tools/                     # geração da documentação e do executável
```

## Privacidade

Planilhas, backups e dados operacionais não devem ser publicados. O repositório contém somente código, documentação e arquivos de distribuição autorizados.
