# big-head

Workspace repository for shared agent skills and tooling across multiple AI coding harnesses.

## 為什麼使用 `.agents/skills/` 而不是 `.agent/skills/`？

為了讓四個主要 harness **原生自動偵測**、不需額外 symlink 或重複拷貝，統一放在 **`.agents/skills/`**（複數）：

| Harness | 原生專案級 skill 路徑 | 支援 `.agents/skills/` | 支援 `.agent/skills/` |
| --- | --- | :---: | :---: |
| OpenCode | `.opencode/skills/`, `.claude/skills/`, `.agents/skills/` | ✅ | ❌ |
| Pi | `.pi/skills/`, `.agents/skills/` | ✅ | ❌ |
| Antigravity CLI | `.agents/skills/`（並相容 `.agent/skills/`） | ✅ | 相容別名 |
| Codex | `.agents/skills/` | ✅ | ❌ |

## 已安裝的上游 Skills

來源：[`anthropics/skills`](https://github.com/anthropics/skills)（精確版本、tree SHA 與 SHA-256 hash 記錄於 [`skills-lock.json`](./skills-lock.json)）

| Skill | 上游路徑 | 授權 |
| --- | --- | --- |
| `doc-coauthoring` | `skills/doc-coauthoring` | 未附 `LICENSE.txt`（保留上游來源資訊） |
| `docx` | `skills/docx` | Apache-2.0（見 `LICENSE.txt`） |
| `pdf` | `skills/pdf` | Apache-2.0（見 `LICENSE.txt`） |
| `pptx` | `skills/pptx` | Apache-2.0（見 `LICENSE.txt`） |
| `skill-creator` | `skills/skill-creator` | Apache-2.0（見 `LICENSE.txt`） |
| `xlsx` | `skills/xlsx` | Apache-2.0（見 `LICENSE.txt`） |

## 上游追蹤與同步設計

採用 **Vendored copy + `skills-lock.json` + 零依賴同步腳本 [`scripts/sync-skills.py`](./scripts/sync-skills.py)**（只需 `git` 與 Python 3 標準庫，不需 Node / `npx` 或 `git submodule`）：

- `commit`：記錄同步時的上游 commit SHA
- `treeSha`：記錄該 skill 子目錄的 git tree SHA，monorepo 其他 skill 更新時不會產生無意義 diff
- `contentHash`：本地目錄的決定性 SHA-256（含相對路徑與執行權限位元），用來偵測本地修改並防止誤覆蓋

### 常用指令

```bash
# 檢查上游是否有更新或本地是否有修改（dry-run；有更新或 drift 時回傳 exit code 1）
python3 scripts/sync-skills.py --check

# 同步所有追蹤中的 skills（以單一 shallow sparse-clone 抓回）
python3 scripts/sync-skills.py

# 只檢查 / 同步指定 skill
python3 scripts/sync-skills.py --check --skill pdf docx
python3 scripts/sync-skills.py --skill pdf docx

# 強制覆蓋本地修改
python3 scripts/sync-skills.py --force

# 暫時針對特定分支或 tag 測試（不會改寫 lockfile 內的 ref）
python3 scripts/sync-skills.py --check --ref <branch-or-tag>
```

### 新增其他上游 Skill

1. 在 `skills-lock.json` 的 `skills` 底下新增一筆（只需填 `source`、`repo`、`ref`、`path`）。
2. 執行 `python3 scripts/sync-skills.py --skill <new-skill>`，腳本會自動抓取並補齊 `commit`、`treeSha`、`contentHash`、`syncedAt`。

## 建議與後續可選增強

1. **自動化檢查更新**：可新增排程 GitHub Action（每週跑 `python3 scripts/sync-skills.py` 並開 PR），但需先在 repo Settings 開啟 workflow 建立 PR 權限。
2. **區分自有與上游 skills**：若未來新增團隊自製 skill，建議同樣放在 `.agents/skills/`，但**不要**加入 `skills-lock.json`（只追蹤第三方上游 skills），即可清楚區隔來源。
3. **執行環境提醒**：部分 document skills 的腳本依賴外部工具（例如 Python 套件 `openpyxl` / `pypdf`、LibreOffice 或 Node.js），使用對應腳本時再按需安裝即可。
