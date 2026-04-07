# auto-organizer-windows

Sistema de organização de arquivos assistido por regras para Windows. Opera via PowerShell com menu interativo, preview, execução, rollback, limpeza automática de pastas vazias e dashboard de BI em HTML.

```text
auto-organizer-windows/
└── mnt/data/auto-organizer-windows/
    ├── engine.ps1
    ├── dashboard.ps1
    ├── dashboard.cmd
    ├── launch-context.ps1
    ├── project-mapper.ps1
    ├── install-context-menu.ps1
    ├── install-context-menu.cmd
    ├── uninstall-context-menu.ps1
    ├── rules.json
    └── _shared/
        └── runs/          ← artefatos de cada execução
```

---

## 1. O que a ferramenta faz

Varre qualquer pasta de origem, detecta automaticamente pastas-projeto e pastas especiais, classifica os arquivos restantes com base em `rules.json` e move tudo para uma **árvore fixa de organização em `D:\`**. Ao final, remove automaticamente as pastas que ficaram vazias na origem.

Quatro modos de operação:

| Modo | O que faz |
|---|---|
| `Preview` | Lista o que seria movido, sem mover nada |
| `Execute` | Aplica o plano do último Preview |
| `RollbackPlan` | Gera plano de reversão a partir do último journal |
| `RollbackExecute` | Executa a reversão |

---

## 2. Conceito central

| Conceito | Valor |
|---|---|
| **Origem selecionada** | Qualquer pasta que você passar — `Downloads`, `Desktop`, `D:\repositorio`, etc. |
| **Raiz gerenciada** | Sempre `D:\` — todos os destinos são resolvidos contra ela |

A pasta de origem define **de onde** a ferramenta lê. `D:\` define **para onde** ela organiza.

---


## 2.1. Detecção automática de pastas

Antes de classificar arquivos soltos, o engine tenta reconhecer pastas inteiras que devem ser movidas como unidade:

- **Projeto** → quando a raiz da pasta contém ao menos um dos marcadores `README.md`, `tsconfig.json` ou `index.html`.
- **Captura web** → quando a pasta segue o padrão `*_files` ou contém a estrutura típica de páginas salvas (`saved_resource*.html`, HTML + múltiplos assets web).
- **Exportação textual** → quando a pasta começa com `_TXT_EXPORT__`.
- **Ferramenta portátil** → quando a raiz concentra binários e arquivos de suporte típicos de pacote portátil.

A precedência operacional é:

1. mover pastas detectadas automaticamente;
2. organizar arquivos soltos remanescentes;
3. remover pastas vazias da origem.

Quando já existir arquivo ou pasta com o mesmo nome no destino, o engine preserva o item existente e renomeia o item novo com o padrão `Nome (1)`, `Nome (2)` e assim por diante.


---

## 3. Como usar

### Via menu interativo

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\launch-context.ps1 -TargetRoot "C:\Users\alede\Downloads"
```

O menu oferece cinco opções:

```
  [1]  Preview          -- lista o que sera movido (nao move)
  [2]  Execute          -- executa a organizacao
  [3]  RollbackPlan     -- gera plano de desfazer a ultima execucao
  [4]  RollbackExecute  -- executa o rollback
  [5]  Mapear pasta     -- gera _STRUCTURE_.md antes de organizar
  [0]  Cancelar
```

**Fluxo recomendado:**

1. `[5]` Mapear a pasta para entender o conteúdo antes de agir *(opcional)*
2. `[1]` Preview — revise o que será movido
3. Ao fim do Preview, o launcher pergunta: **"Prosseguir para o Execute agora?"**
4. Ao fim do Execute, o launcher pergunta: **"Abrir relatório no browser agora?"**

### Via linha de comando direta

```powershell
# Preview
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\engine.ps1 -Mode Preview -TargetRoot "D:\Downloads"

# Execute
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\engine.ps1 -Mode Execute -TargetRoot "D:\Downloads"

# Rollback
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\engine.ps1 -Mode RollbackPlan
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\engine.ps1 -Mode RollbackExecute
```

### Via menu de contexto do Explorer

Clique com o botão direito em qualquer pasta → **Organizar com Auto Organizer**

**Instalar:**
```
install-context-menu.cmd
```

**Remover:**
```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\uninstall-context-menu.ps1
```

---

## 4. Dashboard BI

Gera um HTML autocontido com visão analítica de todas as execuções.

```
dashboard.cmd
```

Ou via PowerShell:
```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\dashboard.ps1
```

O arquivo é salvo em `_shared\dashboard.html` e aberto automaticamente no browser. Contém:

- Resumo executivo por run com score de qualidade
- KPIs: movidos, cobertura, risco operacional, erros, avisos, throughput
- Distribuição por status e por regra
- Insights automáticos
- Tabela detalhada com filtros e busca

---

## 5. Política de segurança

O engine classifica qualquer caminho em três níveis antes de operar:

| Nível | Comportamento | Exemplos |
|---|---|---|
| **FATAL** | Aborta imediatamente | `C:\Windows`, `C:\Program Files`, `AppData`, `OneDrive`, `C:\dev`, dot-folders (`.ssh`, `.gradle`…) |
| **WARN** | Avisa e continua | `C:\Users\alede\Downloads`, `Desktop`, `Documents`, `Music`, `Pictures`, `Videos` |
| **OK** | Silencioso | `D:\` e qualquer disco não-sistema |

---

## 6. Limpeza automática

Ao final de cada Execute, o engine remove automaticamente todas as subpastas que ficaram vazias dentro da pasta de origem — do nível mais profundo para o mais raso. A pasta raiz selecionada nunca é removida.

---

## 7. Validação Preview → Execute

O Execute valida que o último Preview foi gerado para o mesmo `TargetRoot` antes de rodar. Se você mudou a pasta alvo, precisa gerar um novo Preview primeiro. Em caso de divergência, o Execute aborta com mensagem clara:

```
Execute bloqueado: ultimo Preview foi para 'D:\Downloads',
mas TargetRoot atual e 'D:\repositorio'.
Rode -Mode Preview com o TargetRoot correto antes de executar.
```

---

## 8. Estrutura de destino gerenciada

```text
D:\01_Software_e_Instaladores\  Apps, Browsers, DevTools, Drivers, Emuladores, Jogos
D:\02_Trabalho_e_Documentos\    PDF, Planilhas, Documentos, TXT/MD, Dados
D:\03_Midia_e_Design\           Imagens, Audio, Video, Design
D:\04_Projetos_e_Codigo\        Pastas_Projeto, Arquivos_Soltos, Scripts, Banco_de_Dados
D:\05_Compactados\              ZIP_RAR_7Z, Torrents
D:\06_Web_Capturas\             Paginas, HAR, Assets
D:\07_Games_e_Emulacao\         ROMs, Saves, Inputs, Pastas
D:\08_Temporario\               Downloads_Parciais
D:\99_Revisar_Manual\           Arquivos, Pastas  ← fallback para itens sem regra
```

---

## 9. Artefatos por execução

Cada run cria uma subpasta em `_shared\runs\<RunId>_<Mode>\`:

| Arquivo | Conteúdo |
|---|---|
| `engine.log` | Log completo da execução |
| `summary.json` | Estatísticas e metadados da run |
| `preview.csv` | Plano de movimentos (Preview) |
| `journal.csv` | Registro do que foi movido (Execute) |
| `rollback-plan.csv` | Plano de reversão (RollbackPlan) |
| `rollback-journal.csv` | Registro da reversão (RollbackExecute) |

Ponteiros do último artefato de cada tipo ficam na raiz de `_shared\runs\`:

```
latest_preview.txt
latest_execute.txt
latest_rollback_plan.txt
latest_rollback_execute.txt
```

---

## 10. Project Mapper

Gera um `_STRUCTURE__NomeDaPasta.md` com a árvore de diretórios da pasta selecionada, copiado automaticamente para o clipboard. Útil para analisar o conteúdo antes de organizar.

Disponível como opção `[5]` no launcher, ou diretamente:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\project-mapper.ps1 -Path "C:\Users\alede\Downloads"
```

Modos disponíveis: só pastas / pastas + arquivos / lista plana / completo com metadados (tamanho e data).