# AutoPlan Hub

![Ícone do AutoPlan Hub](assets/autoplan-hub-icon.png)

Central local de automações para rotinas operacionais no Windows.

- **Versão:** 0.12.0
- **Desenvolvido por:** Leonardo Aguiar
- **Repositório:** [github.com/LeonardoVenom1k/AutoPlan-Hub](https://github.com/LeonardoVenom1k/AutoPlan-Hub)

## Funcionalidades

### Ambiente de trabalho

- Abre WhatsApp, Outlook e Teams no aplicativo Desktop ou no Chrome.
- Abre Maxtrack GO, Zendesk, ChatGPT, Downloads e Bloco de Notas conforme a configuração salva.
- Pode iniciar com o Windows, abrir as ferramentas selecionadas e permanecer na bandeja.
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
- Esta versão 0.12.0 deve ser validada antes de ser publicada no GitHub.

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
