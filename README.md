# 學術檔案網站

內容都在 `content.xlsx`，PDF 放在 `files/`。推上 GitHub 之後，網站會自動重建。

## 第一次上線

1. 用 VS Code 打開**這個 `academic-site` 資料夾**。不要打開上一層的資料夾，上一層放的是含個資的原始表格。
2. 確認左側檔案清單裡有 `.github/workflows/deploy.yml`。沒有的話，把 `deploy.yml` 拖進 `.github/workflows`；少了它，網站不會自動建置。
3. 左側「原始檔控制」→ **Publish to GitHub** → 登入 → 名稱填 `你的帳號.github.io` → 選 **Public**。
4. 到 GitHub 的 **Settings → Pages**，把 **Source** 改成 **GitHub Actions**。
5. 到 **Actions** 分頁，點進紅色的那一次，按 **Re-run all jobs**。變成綠色勾勾就上線了，網址是 `https://你的帳號.github.io`。

名稱取別的也可以，網址會變成 `https://你的帳號.github.io/名稱/`。

## 平常更新

改 `content.xlsx`，在 GitHub 網頁按 **Add file → Upload files** 上傳同名檔案蓋掉舊的即可。PDF 要先點進 `files/` 資料夾再上傳。

## 在電腦上預覽

```bash
pip install openpyxl
python3 build.py
```

接著打開 `_site/index.html`。畫面會列出找不到的檔案、格式不對的網址、重複的文章，以及還沒換掉的範例。
