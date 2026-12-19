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
