# AutoPlan Hub

![Ícone do AutoPlan Hub](assets/autoplan-hub-icon.png)

Central local de automações para rotinas operacionais.

**Repositório oficial:** [github.com/LeonardoVenom1k/AutoPlan-Hub](https://github.com/LeonardoVenom1k/AutoPlan-Hub)

**Versão:** 0.11.1
**Desenvolvido por:** Leonardo Aguiar

## Automações disponíveis

O rodapé do menu possui um botão `?` que abre a central de ajuda, com acesso ao repositório, à documentação local atualizada e a uma área reservada para futuros vídeos tutoriais. Antes de abrir o Word, o programa verifica a versão publicada, valida sua assinatura e mantém uma cópia em `%LOCALAPPDATA%\AutoPlan Hub\Documentacao`.

Ao abrir uma automação, configuração ou ajuda, o menu é ocultado. Ele reaparece automaticamente quando a janela atual é fechada, mantendo apenas uma tela do AutoPlan Hub visível por vez.

As telas são carregadas no mesmo processo do menu, reduzindo o tempo de espera e evitando o efeito visual de abrir uma segunda cópia do programa. Todas abrem centralizadas, com aparecimento suave, e a troca só oculta o menu depois que a próxima janela está pronta.

## Ajuda e documentação

- O botão `?` abre a central de ajuda.
- `Abrir documentação` verifica o manifesto publicado antes de abrir o arquivo.
- A cópia mais recente é baixada e validada por SHA-256.
- O Word é armazenado em `%LOCALAPPDATA%\AutoPlan Hub\Documentacao`.
- Se a internet estiver indisponível, a cópia local existente continua disponível.
- O documento inclui capa, sumário preenchido, regras operacionais, segurança, referências e histórico de versões.
- O botão do repositório permanece disponível separadamente para consultar código, README e versões.

### Ambiente de trabalho

- É a primeira opção exibida no menu principal.
- Abre WhatsApp, Outlook e Teams no aplicativo Desktop ou no Chrome.
- Abre Maxtrack GO, Zendesk e ChatGPT em abas do navegador.
- Também pode abrir a pasta Downloads e o Bloco de Notas.
- Salva as escolhas no perfil do Windows para não exigir nova marcação a cada uso.
- O menu oferece um botão para abrir imediatamente e outro para configurar as escolhas.
- Pode apenas iniciar o Chrome quando ele já estiver configurado para restaurar as abas anteriores, evitando links duplicados.
- Não fecha o Chrome nem interfere nas abas que já estiverem abertas.
- Pode iniciar junto com o Windows e abrir automaticamente todos os itens selecionados.
- A opção de inicialização automática pode ser ligada ou desligada na tela Configurar.
- A configuração possui rolagem própria para telas menores e mantém os botões de ação fixos no rodapé.

### Módulos planejados

- **Auditoria de localização:** destinado à conferência de alterações de localização em atendimentos já finalizados.
- Os módulos aparecem no menu como `Em desenvolvimento` e permanecem bloqueados até a implementação.
- O menu possui rolagem própria para manter o rodapé e o botão Fechar visíveis em telas menores, sem exigir maximização.

#### Cobrador automático

O terceiro módulo planejado ficará responsável por enviar cobranças de previsão de chegada no horário definido pelo usuário. Ele permanece bloqueado nesta versão. A implementação futura deverá:

- Localizar a confirmação e acessar a ação de responder.
- Inserir a empresa obtida da planilha na mensagem.
- Não cobrar registros cancelados, identificados pela cor vermelha ou pelo texto `Cancelado`.
- Não cobrar atendimentos concluídos em verde.
- Não cobrar registros em `Aguardando ação gestor`.
- Adiar em uma hora os registros MTS identificados em amarelo.
- Usar a seguinte mensagem:

```text
Bom dia, tudo bem?
Já está a caminho do local de atendimento? Qual seria a previsão de chegada, por gentileza?

Empresa: (empresa obtida da planilha)
```

### Consolidador de Planilha Mãe

- Consolida planilhas diárias.
- Compara atualizações da manhã e da tarde.
- Importa o relatório final de inconformidades.
- Atualiza a aba de inconformidades.
- Nas inconformidades de atraso, substitui o estado Agendada pelo resultado do relatório final.
- Registra o horário real no formato `Chegou às 12h35`, sem alterar as abas diárias.
- Leva os motivos encontrados nas planilhas final e diárias para `Informações`.
- Quando existe motivo, mantém somente o motivo em `Informações`, sem o texto de chegada.
- Aceita ajuste de horário de até 4 horas e troca de técnico/prestador ao localizar a mesma visita, sem misturar atendimentos de turnos diferentes.
- Formata datas e horários como `DD/MM/AAAA HH:MM`.
- Aceita pequenas variações nos nomes das abas e tenta reabrir o arquivo antes de falhar.
- Cria um Painel com Tabela Dinâmica nativa do Excel.
- Permite abrir os detalhes das contagens com duplo clique.
- Cria backup antes de atualizar uma Planilha Mãe existente.
- Nas inconformidades, cruza o relatório final pelo ID do contrato mesmo quando o horário foi remarcado.
- Mantém `Etapa Visita` e `Status` com o mesmo resultado final, sem alterar as abas diárias.
- Preserva e prioriza explicações preenchidas em `Informações` nas planilhas diárias; mensagens que contêm somente a chegada continuam padronizadas.

### Gerador de Planilha Rank

- Usa uma Planilha Mãe pronta como fonte da análise mensal.
- Solicita obrigatoriamente o relatório final mais recente para comparar resultados, horários e inconformidades antes de montar os rankings.
- Cruza os registros pelo ID do contrato e aceita troca de técnico ou remarcação de horário quando a correspondência é segura.
- Reproduz a estrutura da planilha de fechamento com dez abas e bases técnicas ocultas.
- Gera os rankings `The Best`, `Ugly` e a relação separada de `No Show`.
- Consolida os painéis de inconformidades, veículos indisponíveis e supervisão.
- Cria quatro Tabelas Dinâmicas nativas do Excel, com filtros e detalhamento por duplo clique.
- Permite selecionar uma Planilha Rank anterior para reaproveitar o cadastro de prestadores por supervisor.
- Indica prestadores novos como `Não mapeado`, evitando atribuições automáticas incorretas.
- Normaliza espaços e pequenas variações nos nomes para não dividir o mesmo prestador em duas linhas.
- Ordena o Painel Veículo Indisponível pelo `Total Geral`, do maior para o menor.
- Exibe o quadro de `No Show` abaixo da tabela principal do `Rank Ugly`, com cabeçalho vermelho.
- Mantém a aba `Inconformidades` com o mesmo padrão visual usado na Planilha Mãe.
- Aplica grades visíveis nos painéis de supervisão e de veículo indisponível.
- Identifica a supervisão pelo campo `Técnico`, usando o prestador apenas quando seu vínculo não é ambíguo.
- Exibe no andamento e no relatório cada associação `Técnico → Supervisão`, sua fonte, os vínculos carregados e quantas ocorrências foram ou não mapeadas.
- Organiza o Painel Supervisão na hierarquia `Supervisão → Prestador`; o técnico é usado apenas para localizar o supervisor correto.
- Gera relatórios divididos em identificação, arquivos utilizados, resultados, detalhamento do processamento e checklist de revisão.
- Ao concluir qualquer geração ou atualização, avisa que a planilha deve ser revisada antes de ser entregue ou usada como versão oficial.
- Aplica uma grade preta fina em toda a aba `Inconformidades` da Planilha Rank, preservando as faixas azuis.
- Compara técnicos por nome completo, nome-base e aproximação segura quando houver um único candidato confiável.
- Quando o prestador estiver vazio no Painel Supervisão, usa o nome do técnico no lugar de `(vazio)`.
- Reproduz um som de notificação ao concluir as automações de Planilha Mãe e Planilha Rank.
- Identifica a entrada mensal como o relatório final mais recente usado para comparar resultados e horários, permitindo atualizações feitas aos poucos.

### Limpeza de planilhas diárias

- Oferece três modelos: Logística, Raízen e SPTrans.
- Logística está disponível nesta versão; Raízen e SPTrans permanecem bloqueadas.
- Mantém todos os registros e cria um novo arquivo, sem sobrescrever a planilha original.
- Permite informar o nome da planilha limpa e lembra esse nome no próximo uso para exigir apenas pequenos ajustes.
- A pasta de saída e o nome do arquivo são campos separados; a extensão `.xlsx` é completada automaticamente.
- O botão `Editar técnicos` mantém duas listas: técnicos MS e prestadores MS destacados em amarelo, com um nome por linha.
- As listas já começam com os técnicos e prestadores existentes, removem duplicidades ao salvar e podem ser restauradas ao padrão.
- O cadastro fica em `%LOCALAPPDATA%\AutoPlan Hub\limpeza_planilhas.json`.
- A planilha limpa congela a primeira linha e usa cabeçalho azul com texto branco, seguindo o padrão da Planilha Mãe.
- Mantém todos os registros; o filtro inicial mostra somente o dia atual e exclui SPTrans da visualização, sem ocultar linhas permanentemente.
- As regras fixas de amarelo do macro permanecem ativas e os nomes cadastrados pelo usuário são acrescentados a elas.
- Reconhece o relatório bruto com cabeçalho na linha 4 e arquivos já estruturados com cabeçalho na linha 1.
- Reorganiza os dados em 16 colunas e ordena pela Data Início.
- Aplica as cores operacionais para Cancelada, Concluído, Em Andamento e Aguardando ação gestor.
- Destaca em amarelo os estados, técnicos, clientes e prestadores previstos na regra da Logística.
- Aplica bordas, larguras, formato de data e filtros.
- Abre inicialmente somente os registros de hoje e oculta clientes SPTrans, sem excluir essas linhas.
- Exibe um resumo da limpeza e o aviso obrigatório de revisão.

## Requisitos

- Windows.
- Python 3.12 ou versão compatível.
- Microsoft Excel instalado.

## Instalação

```powershell
python -m pip install -r requirements.txt
```

## Execução

```powershell
python main.py
```

Também é possível abrir pelo arquivo `Abrir AutoPlan Hub.bat`.

## Executável e atualizações

- O executável pronto para Windows fica na pasta [`executavel`](executavel/).
- O número da versão faz parte do nome, por exemplo `AutoPlan-Hub-v0.11.0.exe`.
- O botão pequeno no rodapé consulta o `manifest.json` publicado no GitHub.
- A consulta é feita automaticamente ao abrir o programa e repetida a cada uma hora enquanto ele permanecer aberto.
- Verde significa que a versão instalada é a mais recente e o botão permanece bloqueado.
- Vermelho significa que existe uma versão mais recente e o botão permite baixá-la.
- Quando uma atualização é encontrada, um aviso central oferece `Atualizar agora`, `Lembrar mais tarde` ou `Ficar nesta versão`.
- `Lembrar mais tarde` volta a avisar em uma verificação futura; `Ficar nesta versão` silencia somente aquela versão publicada.
- Antes da troca, o arquivo baixado é validado pela assinatura SHA-256.
- Após a confirmação, o programa fecha, remove o executável antigo, instala o novo e reinicia.
- Para gerar uma nova distribuição, execute `tools/build_executable.ps1` depois de atualizar `APP_VERSION`.

## Organização

```text
automacoes/
├── ajuda/
│   ├── service.py  # download, integridade e atualização da documentação local
│   └── ui.py       # ajuda, documentação, repositório e área de vídeos tutoriais
├── ambiente_trabalho/
│   ├── service.py  # preferências persistentes e abertura das ferramentas
│   └── ui.py       # seleção entre Desktop, Web, sites, pasta e Bloco de Notas
├── planilha_mae/
│   ├── engine.py   # regras de leitura, comparação e geração do Excel
│   ├── service.py  # criação, atualização, backup e relatório
│   ├── theme.py    # cores e estilos da interface
│   └── ui.py       # tela do consolidador
├── planilha_rank/
    ├── engine.py   # bases, rankings, formatação e Tabelas Dinâmicas
    ├── service.py  # validação, destino e relatório de processamento
    └── ui.py       # tela independente do gerador de Rank
└── limpeza_planilhas/
    ├── service.py  # regras, cores, filtros e geração segura da planilha limpa
    └── ui.py       # seleção do modelo, origem, destino e resumo
atualizacao/
└── service.py      # consulta, validação, download e substituição do executável
executavel/
├── manifest.json   # versão e assinatura usadas pelo atualizador
└── AutoPlan-Hub-vX.Y.Z.exe
```

## Privacidade

Planilhas, relatórios, backups e arquivos com dados operacionais são ignorados pelo Git. Não inclua dados reais no repositório.
O código-fonte pode ser público, mas credenciais, dados pessoais e informações internas não podem ser publicados.

