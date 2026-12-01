# 🏥 NutriBem+ – Gestão de Dietas e Etiquetas Hospitalares

> **NutriBem+** é um sistema desktop moderno integrado com tecnologias web, focado em otimizar o fluxo de trabalho de nutricionistas no ambiente hospitalar. Desenvolvido com **Python e Pandas** no processamento de dados e **HTML, CSS e JavaScript** na interface, o software automatiza a gestão de planilhas, gera painéis analíticos em tempo real e emite etiquetas de dieta e relatórios em PDF prontos para impressão.
> 
> 

---

## ✨ Funcionalidades Principais

* 🎭 **Interface Minimalista e Responsiva**
Interface desktop nativa com alternância entre **Modo Escuro e Modo Claro** (com preferência salva em `localStorage`), organização por setores e editor de dados, além de busca em tempo real por paciente ou leito.


* 📊 **Dashboard Analítico**
Visualização dinâmica da distribuição de dietas com gráficos de rosca (*Doughnut*) via `Chart.js`, higienização de textos (*Data Cleansing*) e agrupamento inteligente com regra *Top 6 + Outras*.


* 🖨️ **Fila de Impressão e Relatórios em PDF**
* Adicione pacientes individualmente ou todos os do setor atual na fila de impressão, com remoção item a item ou limpeza total.


* Geração automatizada de **etiquetas de dieta em matriz** (PDF em A4 com logotipo, data, enfermaria, leito, dieta e observações).


* Emissão de **Relatório de Ocupados** e **Mapa Geral (Auditoria)** para Enfermarias (com células mescladas por ala), UTI e UPA.




* 📝 **Gestor de Dados Integrado**
Edição em tempo real da base de dados (`pacientes.xlsx`) direto na interface, com sugestões de preenchimento (`datalist`), adição e remoção de linhas e salvamento com confirmação via notificações (`Toastify-JS`).



---

## 🛡️ Segurança e Prevenção de Erros Clínicos

* **Higienização de Dados:** Normalização de strings e remoção de acentos para categorizar prescrições sem quebrar o gráfico analítico.


* **Sistema de Alertas Visuais:** Detecção automática de termos críticos no campo de observações (como *alergia*, *broncoaspiração*, *risco*, *restrição severa*, *choque anafilático* e *intolerância*), destacando o registro visualmente.


* **Backups Automáticos e Logs:** Criação de snapshots na pasta `.backups/` antes de sobrescrever a planilha e registro de exceções em `log_erros.txt` via `logger.py`.



---

## 💻 Pré-requisitos

Antes de iniciar, certifique-se de ter:

* 🐍 **Python 3.8 ou superior**


* 📦 **Pip** (Gerenciador de pacotes do Python)


* 💻 Sistema operacional **Windows, Linux ou macOS** (Windows recomendado para abertura nativa de PDFs com `os.startfile`)



---

## 🚀 Tecnologias Utilizadas

### 🧩 Backend

* 🐍 **Python** — Core da aplicação e ponte de controle (`ApiController`)


* 🪟 **PyWebView** — Renderização da interface web em janela desktop e comunicação JS ↔ Python


* 🐼 **Pandas & OpenPyXL** — Leitura, escrita e processamento de planilhas `.xlsx`


* 📄 **ReportLab** — Geração programática de etiquetas e relatórios em PDF



### 🎨 Frontend

* 🧱 **HTML5 & CSS3** (Variáveis nativas para Dark/Light Mode)


* ⚡ **JavaScript (Vanilla)** — Controle de estado, filtros, fila de impressão e integração com `pywebview.api`


* 📊 **Chart.js** — Renderização do gráfico de distribuição de dietas


* 🔔 **Toastify-JS** — Notificações visuais de feedback



---

## 📁 Estrutura do Projeto

```text
NutriBemPlus/
├── __pycache__/          # Cache de bytecode compilado do Python
├── .backups/             # Snapshots automáticos da base de dados (gerado em execução)
├── web/
│   └── index.html        # Interface unificada (HTML, CSS e JS)
├── .gitignore            # Regras de arquivos ignorados pelo Git
├── excel_service.py      # Camada de serviço para leitura, higienização, backup e escrita do Excel
├── favicon.ico           # Ícone da aplicação
├── logger.py             # Utilitário de registro de erros em arquivo de log
├── logo.png              # Logotipo utilizado nos PDFs de etiquetas e relatórios
├── main.py               # Ponto de entrada, janela PyWebView e controller da API
├── pacientes.xlsx        # Base de dados em planilha Excel (gerado/atualizado pela aplicação)
├── pdf_service.py        # Geração de etiquetas em matriz e relatórios em PDF via ReportLab
├── README.md             # Documentação do projeto
└── requirements.txt      # Dependências Python do projeto

```

---

## ⚙️ Como Usar

1️⃣ **Escolha o Setor**

Navegue pelo menu lateral entre **Enfermarias**, **UTI - HRMSS** e **UPA (Urgência)** para visualizar os pacientes e a distribuição de dietas.

2️⃣ **Pesquise e Monte a Fila**

Utilize a barra de busca por paciente ou leito e clique nos cards (ou em **Todos**) para adicionar etiquetas à **Fila de Impressão**.

3️⃣ **Edite Dados no Gestor**

Acesse **Gestor de Dados** para adicionar, alterar ou remover registros por setor e clique em **GUARDAR ALTERAÇÕES** para persistir no Excel.

4️⃣ **Exporte Etiquetas e Relatórios**

Clique em **IMPRIMIR**, **Relatório de Ocupados** ou **Mapa Geral (Auditoria)**, escolha o local de salvamento do PDF e visualize o documento gerado.

---

## ⚙️ Instalação e Execução (Desenvolvimento)

### 1️⃣ Pré-requisitos

* Python 3.8+
* `pip` atualizado

### 2️⃣ Clone o repositório

```bash
git clone https://github.com/ArthurFelipe27/NutriBemPlus.git
cd NutriBemPlus

```



### 3️⃣ Instale as dependências

```bash
pip install -r requirements.txt

```



### 4️⃣ Execute a aplicação

```bash
python main.py

```



---

## 📸 Demonstração

### Dashboard Analítico e Alertas Clínicos

### Gestor de Dados (Edição em Tempo Real)

---

## 🤝 Contribuição

Contribuições são bem-vindas!

1. Faça um **Fork** do projeto
2. Crie uma branch para sua feature

```bash
git checkout -b feature/MinhaFeature

```

3. Faça o commit

```bash
git commit -m "feat: adiciona MinhaFeature"

```

4. Faça o push

```bash
git push origin feature/MinhaFeature

```

5. Abra um **Pull Request**

---

## 🧑‍💻 Autor

**Arthur Felipe**

🔗 LinkedIn: [https://www.linkedin.com/in/arthurfelipedasilvamatos](https://www.linkedin.com/in/arthurfelipedasilvamatos)

🌐 GitHub: [https://github.com/ArthurFelipe27](https://github.com/ArthurFelipe27)

---

## 📝 Licença

Este projeto está licenciado sob a **Licença MIT**. Consulte o arquivo `LICENSE` para mais detalhes.

---

> *"A simplicidade é o último grau de sofisticação."* — **Leonardo da Vinci**