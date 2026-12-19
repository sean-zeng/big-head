# big-head

Workspace repository for shared agent skills and tooling across multiple AI coding harnesses.

## 本地工作區（`workspace/`）

`workspace/` 是大頭與 Sara 的本地工作區（詳細說明見 [`workspace/README.md`](./workspace/README.md)）：

- `workspace/inbox/`：Sara 想請大頭處理的原始檔案
- `workspace/outputs/`：大頭完成的任務產出與交付檔案
- `workspace/tmp/`：過程中的暫存／中介檔
- 除 `README.md` 與三個子資料夾的 `.gitkeep` 外，其餘內容皆被 `.gitignore` 忽略，**不會被 Git 追蹤**。
- 重要產出請另外備份，並避免執行 `git clean -fdX` 以免誤刪工作區檔案。

## Python 環境（`uv`）與跨平台支援

本 repo 使用 **`uv`** 管理 Python 版本（透過 `.python-version` 鎖定 `3.14`），並支援 **macOS 與 Windows**：

```bash
# 首次設定（自動下載 Python 3.14 並建立 .venv）
uv sync

# 執行腳本（macOS / Windows 指令一致）
uv run scripts/sync-skills.py --check

# 臨時需要額外 Python 套件（不污染全域環境）
uv run --with openpyxl python your_script.py
```

### 跨平台一致性設計

- **`.gitattributes`**：統一文字檔使用 `LF` 換行（`.bat`/`.cmd` 除外），避免 Windows Git 的 `core.autocrlf=true` 導致 `contentHash` 不一致。
- **[`scripts/sync-skills.py`](./scripts/sync-skills.py)**：
  - `contentHash` 以相對路徑與檔案內容計算，**忽略 POSIX 執行權限位元**，避免 Windows NTFS 誤報 `LOCAL-DRIFT`。
  - 抓取上游 repo 時加上 `-c core.autocrlf=false`，並以 UTF-8 與 `LF` 寫出 `skills-lock.json`。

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
- `contentHash`：本地目錄的決定性 SHA-256（含相對路徑與檔案內容，忽略 POSIX 執行權限位元以相容 Windows），用來偵測本地修改並防止誤覆蓋

### 常用指令

```bash
# 檢查上游是否有更新或本地是否有修改（dry-run；有更新或 drift 時回傳 exit code 1）
uv run scripts/sync-skills.py --check

# 同步所有追蹤中的 skills（以單一 shallow sparse-clone 抓回）
uv run scripts/sync-skills.py

# 只檢查 / 同步指定 skill
uv run scripts/sync-skills.py --check --skill pdf docx
uv run scripts/sync-skills.py --skill pdf docx

# 強制覆蓋本地修改
uv run scripts/sync-skills.py --force

# 暫時針對特定分支或 tag 測試（不會改寫 lockfile 內的 ref）
uv run scripts/sync-skills.py --check --ref <branch-or-tag>
```

> 註：`scripts/sync-skills.py` 僅依賴 `git` 與 Python 3 標準庫，因此即使未安裝 `uv`，也可直接使用 `python3`（macOS/Linux）或 `python`（Windows）執行。

### 新增其他上游 Skill

1. 在 `skills-lock.json` 的 `skills` 底下新增一筆（只需填 `source`、`repo`、`ref`、`path`）。
2. 執行 `uv run scripts/sync-skills.py --skill <new-skill>`，腳本會自動抓取並補齊 `commit`、`treeSha`、`contentHash`、`syncedAt`。

## 建議與後續可選增強

1. **自動化檢查更新**：可新增排程 GitHub Action（每週跑 `python3 scripts/sync-skills.py` 並開 PR），但需先在 repo Settings 開啟 workflow 建立 PR 權限。
2. **區分自有與上游 skills**：若未來新增團隊自製 skill，建議同樣放在 `.agents/skills/`，但**不要**加入 `skills-lock.json`（只追蹤第三方上游 skills），即可清楚區隔來源。
3. **執行環境提醒**：部分 document skills 的腳本依賴外部工具（例如 Python 套件 `openpyxl` / `pypdf`、LibreOffice 或 Poppler），Python 套件優先透過 `uv run --with` 按需執行。
