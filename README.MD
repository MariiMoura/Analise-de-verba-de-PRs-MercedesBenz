# 🚛 PR Analysis - Daimler Truck Budget Tool

<p align="center">
  <img src="ANALISE_VERBA/IMG/cabecalho.png" alt="Daimler Truck-branded project header with a professional blue and white automotive theme, presenting the PR Analysis budget tool">
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white">
  <img src="https://img.shields.io/badge/Pandas-150458?style=for-the-badge&logo=pandas&logoColor=white">
  <img src="https://img.shields.io/badge/SAP-0FAAFF?style=for-the-badge&logo=sap&logoColor=white">
  <img src="https://img.shields.io/badge/OpenPyXL-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white">
  <img src="https://img.shields.io/badge/Tkinter-FFB000?style=for-the-badge">
</p>

<p align="center">
  <b>Automated Purchase Requisition Budget Analysis</b><br>
  A Windows desktop tool that checks each PR's budget in SAP GUI and writes the result back into the Excel sheet.
</p>

---

## 📖 About the Project

**PR Analysis** automates the budget check of Purchase Requisitions (PRs).

For each PR in the Excel sheet, the tool drives **SAP GUI** (through SAP GUI Scripting), opens the right budget report (**ME53N**, **S_ALR_87013620** or **S_ALR_87012999**), exports it to a TXT file, reads the budget from that file and writes the result in the sheet's **Comentários** column.

It was created to reduce manual work, keep the analysis consistent and speed up the budget review.

---

## ✨ Features

- ✅ Desktop screen in Tkinter (no browser needed)
- ✅ Plan selection with **FC**, **EA** or **BP** plus the plan year
- ✅ Reads the PR spreadsheet and **writes the results into the same file**
- ✅ Drives SAP GUI automatically (ME53N, internal order settlement rule, 620 and 999 reports)
- ✅ Exports the SAP reports to TXT and reads the budget from them
- ✅ PRs without an internal order and maintenance PRs (type G) are checked **in one batch** in the 620 report
- ✅ Project PRs (type A) are classified without opening SAP
- ✅ PRs that already have a comment are skipped, so a run can be resumed
- ✅ Progress log on screen; results are saved even if the run stops halfway

---

## 🚀 How to Run

**Requirements**

- Windows with **Python 3** installed (with *Add python.exe to PATH* checked)
- **SAP GUI open and logged in**, with **SAP GUI Scripting** enabled
- Python packages: `pandas`, `openpyxl`, `pywin32` (installed automatically on the first run)

**Steps**

1. Open SAP GUI and log in.
2. Double-click [`FRONT+BACKEND/abrir-tela.bat`](./FRONT+BACKEND/abrir-tela.bat).
3. Choose the plan and year, the PR Excel file and the folder where the TXT files will be saved.
4. Click **▶ Rodar análise** and keep the window open until it finishes.

> ⚠️ **The chosen Excel file is overwritten with the results.** Make a backup first and keep the file **closed** while the analysis runs.

The script can also run without the screen: edit `VERSAO_PLANO`, `ANO_PLANO`, `ARQUIVO_EXCEL` and `DOWNLOADS` at the top of [`analise_pr.py`](./FRONT+BACKEND/analise_pr.py) and run `python analise_pr.py`.

---

## 🖼️ Application Interface

<p align="center">
  <img src="ANALISE_VERBA/IMG/main_screen.png" width="600" alt="PR Analysis main screen with the plan buttons FC, EA and BP, the year field, the Excel file and the TXT folder">
</p>

| Step | Field | What it does |
|---|---|---|
| 01 | **Tipo de plano** | **FC** sends `5E1`, **EA** sends `5E2` and **BP** sends `O` + the last two digits of the year (2027 → `O27`). The year (4 digits) is used in all three. |
| 02 | **Excel das PRs** | The PR spreadsheet. It is read and then overwritten with the results. |
| 03 | **Pasta dos TXTs** | Folder where the robot **saves** the reports it exports from SAP. You don't need to provide any TXT. |

The screen remembers the last choices in `tela_config.json`.

---

## 📊 Spreadsheet Columns

Only the first sheet is used. Column names are matched ignoring case, accents and extra spaces.

| Column | Required | Used for |
|---|---|---|
| `PR` | Yes | PR number opened in ME53N |
| `Comentários` | Yes | Where the result is written. Rows that already have a comment are skipped. |
| `Tipo de Ordem` | Yes | Type A (`XXXA`), type G (`XXXG`) and type M (`XXXM`) |
| `Internal Order` | No | Empty = PR without internal order (checked in the 620 batch). If the column doesn't exist, every PR goes through ME53N. |
| `Centro de Custo` | For PRs without IO and type G | Cost center used in the 620 batch |
| `Classe de Custo` | For PRs without IO and type G | Cost element used in the 620 batch for PRs without IO. With type G PRs the column must exist, but its values are not used. |
| `Valor` | No | Only shown in the log. **The PR value is not part of the budget rule.** |

---

## 🏗️ Business Process Flow

```mermaid
flowchart TD

    A["📥 Read PR spreadsheet"] --> B{"Comment already filled?"}
    B -->|Yes| SKIP["⏭️ Skip"]
    B -->|No| C{"Order type"}

    C -->|"Ends in A"| TA["📝 PR Projetos, tipo A<br/>(no SAP)"]
    C -->|"Ends in G"| TG["🔗 620 batch<br/>CCs + group R5001-021<br/>Plan − Actual"]
    C -->|"Other, Internal Order empty"| SI["🔗 620 batch<br/>CCs + cost elements<br/>Plan − Actual − Commitment"]
    C -->|"Other, with Internal Order"| ME["🔗 ME53N<br/>account assignment"]

    ME -->|"Cost center"| R620["🔗 620 for the CC + G/L account<br/>'disponível' column"]
    ME -->|"Internal order"| NOR["🔗 Settlement rule<br/>+ status (Controle tab)"]

    NOR -->|"Rule M/ORS or type ends in M"| ORS["📝 ORS"]
    NOR -->|"Status ≠ 30"| ACT["📝 IO ACT"]
    NOR -->|"Receiver is not CCS"| REC["📝 Receiver type"]
    NOR -->|"Receiver CCS"| R999["🔗 999 for the IO<br/>(cost element group cleared)<br/>Plan − Actual"]

    TG --> RES
    SI --> RES
    R620 --> RES
    R999 --> RES
    RES{"Balance ≥ 0?"}
    RES -->|Yes| OK["✅ Aprovar / com verba"]
    RES -->|No| NO["❌ Sem budget / sem verba"]

    TA --> OUT
    ORS --> OUT
    ACT --> OUT
    REC --> OUT
    OK --> OUT
    NO --> OUT
    OUT["📤 Result written in Comentários"]
```

### Budget rules

| PR group | SAP report | Balance used | Approved when |
|---|---|---|---|
| Internal order (IO) with CCS receiver | S_ALR_87012999 (`Custos` line) | **Plan − Actual** (commitment is not subtracted) | Plan > 0 and balance ≥ 0 |
| Cost center found in ME53N | S_ALR_87013620 (`Sobreab./subabsorção` line) | SAP's `disponível` column | balance ≥ 0 |
| Without internal order (batch) | S_ALR_87013620 with all CCs and cost elements | **Plan − Actual − Commitment** for the CC + cost element | balance ≥ 0 |
| Type G – maintenance (batch) | S_ALR_87013620 with all CCs and group `R5001-021` | **Plan − Actual** for the CC | balance ≥ 0 |

### Results written in the sheet

| Result | Meaning |
|---|---|
| `Aprovar` | There is budget |
| `Sem budget` | No budget (or IO with no plan) |
| `PR Projetos, tipo A` | Type A order; SAP is not opened |
| `PR manutenção, com verba` / `PR manutenção, sem verba` | Type G order |
| `ORS` | IO with settlement rule M/ORS, or order type ending in M |
| `IO ACT` | IO whose status number is not 30 |
| Receiver type code | IO settled to something other than a cost center (CCS); the code shown in the settlement rule is written |
| `Erro: …` | The PR could not be analyzed (message explains why) |

---

## 🏛️ System Architecture

```mermaid
flowchart LR

    USER["👤 User"]
    UI["🖥️ Desktop screen<br/>tela.py (Tkinter)"]
    PROCESSOR["⚙️ Analysis script<br/>analise_pr.py"]
    SAP["🔗 SAP GUI Scripting<br/>ME53N / 620 / 999"]
    TXT["📄 Exported TXT reports"]
    EXCEL["📊 PR spreadsheet"]

    USER --> UI
    UI -->|"plan, year, file, folder"| PROCESSOR
    EXCEL --> PROCESSOR
    PROCESSOR --> SAP
    SAP --> TXT
    TXT --> PROCESSOR
    PROCESSOR -->|"results"| EXCEL
    PROCESSOR -->|"progress log"| UI
```

---

## 📁 Project Structure

```text
📦 ANALISE_VERBA
│
├── 📂 FRONT+BACKEND            ← the application
│   ├── 🚀 abrir-tela.bat       installs the packages (first time) and opens the screen
│   ├── 🖥️ tela.py              desktop screen (Tkinter)
│   ├── ⚙️ analise_pr.py        SAP automation and budget rules
│   ├── 🗓️ planos.py            FC/EA/BP + year → SAP plan version
│   ├── 📋 requirements-tela.txt
│   ├── 🖼️ cabecalho.png        screen header image (used when the folder is copied alone)
│   └── 📖 README.md / LEIA-ME.txt / processo.txt
│
├── 📂 IMG                      header and screenshot used by this README and by the screen
├── 📄 processo.md              original description of the manual process
└── 📖 README.MD
```

---

## ⚙️ Technologies Used

<p align="center">
  <img src="https://skillicons.dev/icons?i=python,git,github,vscode" />
  <img src="https://cdn.simpleicons.org/json/3776AB" width="48" height="48" alt="JSON" />
  <img src="https://cdn.simpleicons.org/sap/0FAAFF" width="48" height="48" alt="SAP" />
</p>

- **Pandas** and **OpenPyXL**: read the spreadsheet and write the results keeping its formatting
- **pywin32**: talks to SAP GUI Scripting (COM)
- **Tkinter**: desktop screen
- **Threading**: runs the analysis without freezing the screen
- **Pathlib** and **JSON**: files, folders and the saved screen choices
