# 六年級學生評語產生器

單一 HTML 靜態網站，可直接部署到 Render Static Site、Netlify、Vercel、GitHub Pages 或任何靜態主機。

## 本機預覽

```bash
python3 -m http.server 8765
```

然後開啟：

```text
http://localhost:8765
```

## Render 部署

1. 將此資料夾推到 GitHub、GitLab 或 Bitbucket。
2. 在 Render 建立 Blueprint 或 Static Site。
3. 若使用 Blueprint，Render 會讀取 `render.yaml`。
4. 若手動建立 Static Site：
   - Build Command 留空
   - Publish Directory 設為 `.`

## 使用注意

- Anthropic API key 會存在使用者瀏覽器的 `localStorage`。
- Firebase 設定也由使用者在瀏覽器中填入，部署檔案本身不包含密鑰。
- 這個頁面會從 CDN 載入 XLSX、Firebase SDK 和 Google Fonts，因此使用時需要網路。
