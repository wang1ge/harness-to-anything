# quotes.toscrape.com

回归「带隐藏字段的真实登录表单」：`POST /login` 带 `csrf_token`，任意非空账号密码都接受。
用例填 `turing` / `password` → 提交 → navbar 出现 `Logout` → 退出 → 回游客态（出现 `Login`、没有 `Logout`）。

注意：本机无头 Edge 上 navbar 的 Logout 鼠标点击不触发导航（3/3），用例改用 DOM `.click()`；
详见上一级 `README.md` 的「环境怪癖」。2026-12-13 实测 3/3，单轮 3.5–3.9 秒。