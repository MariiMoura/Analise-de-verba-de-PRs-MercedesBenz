# Análise de PRs — tela no Windows

Roda no computador de quem faz a análise (Windows), com o **SAP GUI aberto e logado**
e o **SAP GUI Scripting** habilitado. Não usa navegador nem servidor.

## Como usar

1. Deixe o SAP GUI aberto e logado.
2. Dê dois cliques em **`abrir-tela.bat`**. Na primeira vez ele instala `pandas`, `openpyxl` e `pywin32`.
3. Na tela:
   - **01 Tipo de plano:** escolha **FC**, **EA** ou **BP** e digite o ano com 4 dígitos.
     A tela mostra o código que vai para o SAP (ex.: `→ SAP: 5E2 · 2026`).
   - **02 Excel das PRs:** a planilha com as PRs. **Ela é sobrescrita com os resultados**: faça backup
     e deixe o arquivo fechado.
   - **03 Pasta dos TXTs:** pasta onde o robô **salva** os relatórios que exporta do SAP.
4. Clique em **▶ Rodar análise**. O andamento aparece na própria tela; não feche a janela até terminar.

A tela lembra as últimas escolhas em `tela_config.json`. Quando aberta pelo `abrir-tela.bat`
(sem janela preta), as mensagens vão para `tela.log`.

| Botão | Código enviado ao SAP |
|---|---|
| FC | `5E1` |
| EA | `5E2` |
| BP | `O` + os 2 últimos dígitos do ano (2027 → `O27`) |

## Colunas da planilha

Os nomes são comparados sem diferenciar maiúsculas, acentos e espaços. Só a primeira aba é usada.

| Coluna | Obrigatória | Para que serve |
|---|---|---|
| `PR` | Sim | Número da PR aberta na ME53N |
| `Comentários` | Sim | Onde o resultado é gravado. Linhas que já têm comentário são puladas. |
| `Tipo de Ordem` | Sim | Identifica tipo A (`XXXA`), tipo G (`XXXG`) e tipo M (`XXXM`) |
| `Internal Order` | Não | Vazia = PR sem IO (vai para a 620 em lote). Se a coluna não existir, todas as PRs passam pela ME53N. |
| `Centro de Custo` | Para PRs sem IO e tipo G | CC usado na 620 em lote |
| `Classe de Custo` | Para PRs sem IO e tipo G | Classe usada na 620 em lote das PRs sem IO. Com PRs tipo G a coluna precisa existir, mas os valores não são usados. |
| `Valor` | Não | Só aparece no log. **O valor da PR não entra na regra de verba.** |

## O que o robô faz com cada PR

1. **Tipo A** (`XXXA`): grava `PR Projetos, tipo A` sem abrir o SAP.
2. **Com Internal Order** (nem A nem G): abre a PR na **ME53N** e lê a classificação contábil.
   - **Centro de custo:** roda a **620** com o CC e a conta razão e usa a coluna `disponível`
     da linha `Sobreab./subabsorção`.
   - **Ordem interna:** abre a norma de apropriação e lê o *Nº status* na aba Controle.
     - Norma M/ORS ou tipo de ordem terminado em M → `ORS`.
     - Nº status diferente de 30 → `IO ACT`.
     - Receptor diferente de CCS → grava o tipo de receptor que aparece na norma.
     - Receptor CCS → roda a **999** com a IO (o campo *Grupo de classes de custo* é apagado
       antes do F8) e calcula **Plano − Real** da linha `Custos`. O compromisso não entra na conta.
       IO sem plano fica `Sem budget`.
3. **Sem Internal Order** (nem A nem G): todos os CCs e classes vão de uma vez para a **620**.
   Saldo = **Plano − Real − Compromisso** do CC + classe.
4. **Tipo G** (`XXXG`, manutenção): todos os CCs vão de uma vez para a **620** com o grupo de
   classes `R5001-021`. Saldo = **Plano − Real** do CC.

Regra de saldo: com saldo **≥ 0** a PR recebe `Aprovar` (tipo G: `PR manutenção, com verba`);
abaixo de zero, `Sem budget` (tipo G: `PR manutenção, sem verba`). Quando algo falha, a PR recebe
`Erro: …` com o motivo.

### TXTs gravados na pasta escolhida

| Arquivo | Origem |
|---|---|
| `<número da PR>.txt` | 620 ou 999 de cada PR que passa pela ME53N |
| `PLNAJEADO_CC.TXT`, `COMPROMISSO_CC.TXT`, `REAIS_CC.TXT` | 620 em lote das PRs sem IO |
| `PLANG.TXT`, `REALG.TXT` | 620 em lote das PRs tipo G |

Arquivos com esses nomes que já estiverem na pasta são apagados antes de cada exportação.

### Gravação do Excel

O resultado é gravado no próprio arquivo, mantendo a formatação: no máximo a cada 30 segundos
durante a análise e sempre no final, mesmo se a análise parar por erro ou Ctrl+C. Se o Excel
estiver aberto no início, a análise nem começa e pede para fechar o arquivo.

## Rodar sem a tela

O `analise_pr.py` funciona sozinho. Ajuste no topo do arquivo `VERSAO_PLANO`, `ANO_PLANO`,
`ARQUIVO_EXCEL` e `DOWNLOADS` (pasta dos TXTs) e rode:

```powershell
python analise_pr.py
```

## Arquivos desta pasta

| Arquivo | Para que serve |
|---|---|
| `abrir-tela.bat` | Instala os pacotes (só na primeira vez) e abre a tela |
| `tela.py` | A tela (Tkinter). Troca `VERSAO_PLANO`, `ANO_PLANO`, `ARQUIVO_EXCEL` e `DOWNLOADS` e chama `processar()` |
| `analise_pr.py` | Automação do SAP e regras de verba |
| `planos.py` | Converte FC/EA/BP + ano no código do plano do SAP |
| `requirements-tela.txt` | Pacotes: `pandas`, `openpyxl`, `pywin32` |
| `cabecalho.png` | Imagem do topo da tela |
| `tela_config.json` | Últimas escolhas da tela (criado sozinho) |
| `tela.log` | Mensagens da tela quando aberta sem janela preta |

Se o `analise_pr.py` mudar, troque o arquivo nesta pasta e abra a tela de novo.
