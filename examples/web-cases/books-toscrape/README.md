# books.toscrape.com

只读练习站点，回归「列表 → 鼠标翻页 → 断言」这条最常用的读取链路：
第 2 页 20 本书（`article.product_pod`）→ 点 `li.next a` → URL 到 `page-3`、`li.current` 是 `Page 3 of 50`。

跑法见根目录 `README.md` 与 `docs\web-cases.md` §6。2026-12-13 实测 3/3，单轮 6.4–7.0 秒（含浏览器启停）。