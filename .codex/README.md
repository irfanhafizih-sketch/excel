# 新會話預設儲存庫與檔案交付

- 預設儲存庫：`https://github.com/dumarstoft-ship-it/excel.git`
- 雲端目錄：`/workspace/excel-dumarstoft`
- 預設分支：`main`

## 需要在介面儲存的一次性設定

儲存庫內的檔案不會自行修改 ChatGPT 的全域設定。若要讓後續新會話自動選擇本儲存庫，請把以下文字存入使用中的專案指令或全域自訂指令：

```text
預設工作儲存庫為 https://github.com/dumarstoft-ship-it/excel.git。
每次開始有雲端工作區的新會話時，先連接這個儲存庫，預設放在 /workspace/excel-dumarstoft，使用 main 分支。
目錄不存在時先複製；已經存在時先核對 origin，保留已有修改與正在使用的工作分支。
開始任務前閱讀儲存庫根目錄 AGENTS.md、CLAUDE.md，沿用既有客戶目錄與帳套規則。
最終交付檔案保存到本儲存庫，更新 README.md 版本紀錄，提交並推送到 GitHub；同時在聊天中提供同版本的可下載附件或檔案連結。
推送前確認儲存庫仍為私人；確認推送成功後再報告已同步。
當次任務有其他明確要求時，以當次要求為準。
```

若平台支援 Bash 環境初始化腳本，也可以把 [connect.sh](connect.sh) 的內容存入該設定。它能在空環境下載儲存庫，或重用已有工作區；私人儲存庫仍需要該環境有可用的 GitHub 授權。

這份說明和儲存庫檔案不代表平台的全域自訂指令或環境初始化設定已經完成。

## 連接腳本

- 目錄不存在時下載儲存庫；目錄屬於其他儲存庫或已有非 Git 檔案時停止，不覆蓋。
- 重用正確的儲存庫時取得遠端更新。只有工作區乾淨且位於預設分支，才執行快進更新。
- 已有修改、其他工作分支、分離的 HEAD 均保留；本地與遠端分叉時停止，不強制重設。
- 有 GitHub CLI 時，將它作為目前 Git 憑據設定的後備來源；不把憑據寫進檔案。
- 可用 `EXCEL_REPO_DIR`、`EXCEL_REPO_URL`、`EXCEL_REPO_BRANCH` 指定其他目錄或測試儲存庫。

在已下載的工作區中執行：

```bash
bash /workspace/excel-dumarstoft/.codex/connect.sh
```

## 交付

依根目錄 [AGENTS.md](../AGENTS.md) 與 [CLAUDE.md](../CLAUDE.md) 執行：客戶帳套存入對應客戶的 `最新版/`、更新版本紀錄並推送，同時把相同版本的下載副本交給使用者。
