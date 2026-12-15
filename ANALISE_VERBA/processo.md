## PROCESSO ANALISE DE VERBA

--> Comparar a coluna valor da PR (Range de Valor - coluna D) com o compromissado, saldo e plano
    se o saldo estiver positivo (plano-efetivo) verificar se o valor da PR está incluso no compromissado, se sim pode aprovar
--> se a diferença de plano e efetivo estiver negativa a PR não pode ser aprovada por falta de verba


--> Inicialmente o código precisa entrar no SAP, na transação ME53N para abrir a PR (na coluna de PR da planilha de extração)
--> ao colocar a PR na transação (shift+F5) verificar se ela está direcionada a uma IO ou a um CC

# CC - centro de custo
    --> se ela estiver direcionada a um CC é necessário abrir a transação 620 e preencher os campos do CC e da classe de custo (q na ME53N é a conta razão) e após preencher dar F8 e fazer o processo de verificação de verba

# IO - Internal Ordem
    --> se for direcionada a uma IO primeiro precisa entrar na IO e na norma de apropriação para ver se está sendo distribuida em um ou mais centros de custos, se estiver seguir esse passo a passo: 
        --> abrir a transação 999, preencher o campo grupo de ordens com a IO da PR (ME53N), dar F8 e fazer o processo de verificação de verba 
    --> se a PR não tiver um ou mais CC na norma de apropriação, preencher a coluna de comentários do excel com tipo dela (Obj. Resultado; IMO; etc) que estará no texto da norma de apropriação 

# passo a passo

Ler Excel

    Para cada PR:
Abrir ME53N

Capturar:
    - Valor PR
    - Conta Razão
    - Área de Custos
    - Tipo de imputação

    Se CC:
        Consultar transação 620
        Validar verba

    Se IO:
        Abrir Norma de Apropriação
 
        Se existir CC receptor:
            Consultar transação 999
            Validar verba

        Se NÃO existir CC receptor:
            Registrar tipo encontrado
            Ex:Obj. Resultado; IMO; Centro Lucro

Salvar resultado no Excel


# Arquitetura

Excel

↓
PR*
*
ME53N

↓
CC*?
*─*Sim
│  └─ 620
│    *└─ verifica a verba
│*└─ Não (é uma IO)
   └* abrir norma de Apropriação

      Possui*CCS na norma ?

      ├─ Sim
      ├─ voltar para a tela inicial da ME53N , copiar a IO 
      │* └─ abrir 999
     *│*    └─ ver se tem plano disponível linha Custos
   *  │
      └─ Não
         └─ escrever tipo do receptor
            *Obj. resultado, IMO, PEP...

OBS: 
    Para fazer a leitura de verba, vamos fazer uma extração txt da transação pois assim  fica mais facil do cod fazer a leitura dos valores de compromisso, plan e usado




    