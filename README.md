# 📂 Auto Organizer Windows

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-blue.svg?style=flat-square&logo=powershell)](https://microsoft.com/powershell)
[![Platform](https://img.shields.io/badge/Platform-Windows-0078D6.svg?style=flat-square&logo=windows)](https://www.microsoft.com/windows)
[![License](https://img.shields.io/badge/License-MIT-green.svg?style=flat-square)](LICENSE)

![Auto Organizer Hero](hero_auto_organizer_1775599117897.png)

### Sistema de organização de arquivos inteligente e assistido por regras.

Transforme o caos das suas pastas de download e desktop em uma estrutura lógica e limpa. O **Auto Organizer** utiliza um motor de regras avançado em PowerShell para classificar, mover e documentar seus arquivos automaticamente, com total segurança e capacidade de reversão.

---

## 🚀 Destaques

-   **🔍 Detecção Inteligente:** Reconhece automaticamente pastas de projetos (Node, Python, C#), capturas web, binários portáteis e muito mais.
-   **📊 Dashboard de BI:** Gere relatórios analíticos em HTML puro com métricas de qualidade, KPIs e insights sobre sua organização.
-   **🛡️ Segurança em Primeiro Lugar:** Níveis de risco operacional (FATAL, WARN, OK) para proteger pastas críticas do sistema.
-   **↩️ Rollback Total:** Arrependeu-se? O sistema gera um plano de reversão completo e restaura tudo ao estado original.
-   **🖱️ Integração com Explorer:** Use o menu de contexto do Windows para organizar qualquer pasta com dois cliques.
-   **🧹 Autolimpeza:** Remove automaticamente pastas vazias após a movimentação, deixando apenas o que importa.

---

## 📁 Estrutura do Projeto

O sistema é modular e focado em portabilidade dentro do ecossistema Windows:

```text
auto-organizer-windows/
└── mnt/data/auto-organizer-windows/
    ├── engine.ps1          # O "corpo" do sistema: lógica de movimentação e regras
    ├── dashboard.ps1       # O "cérebro" analítico: gera o BI em HTML
    ├── launch-context.ps1  # A "interface": menu interativo para o usuário
    ├── project-mapper.ps1  # Utilitário: mapeia a estrutura da pasta em Markdown
    ├── install-context-menu.ps1 # Integração: adiciona ao botão direito do Windows
    ├── rules.json          # Configuração: onde você define suas regras
    └── _shared/runs/       # Histórico: journals e logs de cada execução
```

---

## 🛠️ Modos de Operação

| Modo | Descrição |
| :--- | :--- |
| **`Preview`** | **Simulação.** Mostra exatamente o que será feito sem alterar nenhum arquivo. |
| **`Execute`** | **Execução.** Aplica o plano gerado no último Preview com validação de alvo. |
| **`RollbackPlan`** | **Preparação.** Analisa o último journal e cria um plano para desfazer as alterações. |
| **`RollbackExecute`** | **Restauração.** Move os arquivos de volta para as pastas de origem originais. |

---

## 🚦 Como Começar

### 1. Instalação (Menu de Contexto)
Para a melhor experiência, instale a integração com o Windows Explorer:

```powershell
.\mnt\data\auto-organizer-windows\install-context-menu.cmd
```

*Agora basta clicar com o botão direito em qualquer pasta e selecionar "Organizar com Auto Organizer".*

### 2. Uso via CLI (Menu Interativo)
Se preferir o terminal, o launcher guia você por todo o processo:

```powershell
powershell -File .\mnt\data\auto-organizer-windows\launch-context.ps1 -TargetRoot "C:\Caminho\Para\Pasta"
```

### 3. Visualizando Resultados
Após organizar, abra o dashboard para ver as estatísticas:

```powershell
.\mnt\data\auto-organizer-windows\dashboard.cmd
```


---

## ⚖️ Política de Segurança

O sistema é treinado para evitar desastres. Cada caminho de destino e origem é validado:

-   🔴 **FATAL:** Bloqueio imediato. Nunca mexe em `C:\Windows`, `C:\Program Files`, `AppData`, ou diretórios de sistema/dev sensíveis.
-   🟡 **WARN:** Solicita confirmação manual. Pastas de perfil de usuário como `Documents` ou `Desktop`.
-   🟢 **OK:** Operação livre em discos secundários (`D:\`, `E:\`) ou pastas de download.

---

## ⚙️ Customização de Regras (`rules.json`)

Você pode estender o comportamento editando o `rules.json`. O sistema suporta:
-   **Regex e Extensões:** Direcione `.pdf` para documentos e `.exe` para instaladores.
-   **Mapas de Origem:** Defina destinos específicos dependendo de onde o arquivo veio.
-   **Fallbacks:** Tudo o que não for classificado vai para `99_Revisar_Manual`.

---

## 📈 Dashboard de BI

O relatório gerado em `_shared/dashboard.html` oferece uma visão profissional:
- **Score de Qualidade:** Quão bem organizada está sua pasta?
- **Throughput:** Velocidade de processamento e volume de dados.
- **Risco Operacional:** Quantos conflitos ou avisos foram gerados.
- **Tabela Filtrável:** Busque por extensões, datas ou regras específicas.

---

## 📝 Notas de Versão
-   **v1.0.0:** Lançamento inicial com motor PowerShell Core.
-   **v1.1.0:** Adicionado dashboard de BI e suporte a projetos Node/Python.
-   **v1.2.0:** Implementado sistema de proteção de caminhos e rollback atômico.

---

## 🗺️ Project Mapper

Utilitário para análise de estrutura antes da organização. Gera um arquivo `_STRUCTURE_*.md` e copia para o clipboard.

```powershell
powershell -File .\mnt\data\auto-organizer-windows\project-mapper.ps1 -Path "C:\Users\alede\Downloads"
```

**Modos disponíveis:**
- Só pastas
- Pastas + Arquivos
- Lista plana
- Completo com metadados (tamanho e data)

---
*Desenvolvido com ☕ e PowerShell por SandroBreaker.*