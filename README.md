# 📊 Excel Report Automation

> Pipeline automatizado de geração de relatórios Excel com Python — execução agendada, formatação condicional, fórmulas complexas e zero intervenção humana.

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?style=flat&logo=python&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-openpyxl%20%2B%20xlwings-217346?style=flat&logo=microsoft-excel&logoColor=white)
![Agendado](https://img.shields.io/badge/execução-02h00%20diário-blueviolet?style=flat)
![Status](https://img.shields.io/badge/status-production-brightgreen)

---

## 📌 Sobre o Projeto

Solução completa para geração automática de relatórios Excel a partir de dados extraídos de APIs e bancos de dados. Desenvolvida para o setor bancário, com execução diária agendada às 02h00, garantindo que os relatórios estejam prontos no início do expediente — sem nenhuma intervenção manual.

**Problema resolvido:** analistas gastavam horas diárias copiando dados e formatando planilhas. Hoje o processo é 100% automático.

---

## ⚙️ Funcionalidades

- ✅ **Extração de dados** — Conexão com SQL Server e APIs REST
- ✅ **Multi-abas** — Geração de workbooks com múltiplas planilhas organizadas
- ✅ **Formatação condicional** — Regras automáticas de cor por status/valor
- ✅ **Fórmulas complexas** — Inserção e AutoFill de fórmulas Excel (SOMASE, PROCV, etc.)
- ✅ **Agendamento** — Execução diária via Task Scheduler (Windows) ou cron (Linux)
- ✅ **Logging** — Registro de execuções com status e erros
- ✅ **Tratamento de erros** — Retry automático e notificação em caso de falha

---

## 🚀 Como Usar

### 1. Clone o repositório
```bash
git clone https://github.com/yaneskenazi/excel-report-automation.git
cd excel-report-automation
```

### 2. Instale as dependências
```bash
pip install -r requirements.txt
```

### 3. Configure o ambiente
```env
DB_SERVER=seu_servidor
DB_NAME=sua_base
DB_USER=usuario
DB_PASSWORD=senha
API_URL=https://sua-api.com
OUTPUT_PATH=C:/Relatorios/
```

### 4. Execute
```bash
python main.py
```

---

## 🗂️ Estrutura do Projeto
excel-report-automation/
│
├── main.py
├── config.py
├── requirements.txt
├── .env.example
│
├── extractors/
│   ├── sql_extractor.py
│   └── api_extractor.py
│
├── builders/
│   ├── workbook_builder.py
│   ├── formatter.py
│   └── formula_engine.py
│
├── scheduler/
│   └── task_setup.py
│
└── logs/
└── report_automation.log

---

## 🔑 Abordagem Técnica

| Etapa | Biblioteca | Motivo |
|---|---|---|
| Criação do arquivo | `openpyxl` | Sem dependência do Excel instalado |
| Formatação condicional | `openpyxl` | Suporte nativo a regras |
| AutoFill de fórmulas | `xlwings` | openpyxl não suporta AutoFill real |
| Renderização final | `xlwings` | Garante que fórmulas calculem corretamente |

---

## 🧰 Tecnologias

| Tecnologia | Uso |
|---|---|
| Python 3.10+ | Linguagem principal |
| `openpyxl` | Criação e formatação de Excel |
| `xlwings` | AutoFill e renderização de fórmulas |
| `pyodbc` | Conexão com SQL Server |
| `requests` | Extração via API |
| `schedule` | Agendamento de tarefas |
| `python-dotenv` | Gerenciamento de credenciais |

---

## 📄 Licença

MIT License — livre para uso e adaptação.

---

> Desenvolvido por **Yan Eskenazi** · [LinkedIn](https://linkedin.com/in/yaneskenazi)
