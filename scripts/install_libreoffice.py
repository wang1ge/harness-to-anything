"""把 LibreOffice 解包到工作区（不需要管理员权限，也不写注册表）。

做法：从 download.documentfoundation.org 取最新稳定版 MSI，用 `msiexec /a`（管理安装 = 只展开文件）
解包到 .tools/libreoffice，然后找出 soffice.exe。

为什么要它：Excel 的 ExportAsFixedFormat 会被 Foxit 之类的加载项劫持并弹对话框卡死；
soffice --headless --convert-to pdf 完全绕开 Office 进程，还能顺手支持 docx/pptx。

注意：msiexec 需要 Windows Installer 服务，在受限会话里会返回 1601，请在普通桌面 shell 里运行。

    python scripts/install_libreoffice.py
"""
import os
import re
import subprocess
import sys
import urllib.request

BASE = "https://download.documentfoundation.org/libreoffice/stable/"
SCRIPTS = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(SCRIPTS)
TOOLS = os.path.join(REPO, ".tools")
DEST = os.path.join(TOOLS, "libreoffice")
DL = os.path.join(TOOLS, "dl")
UA = {"User-Agent": "hta-setup/0.1"}


def get(url, timeout=120):
    return urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=timeout).read()


def fetch(url, dest):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=600) as r, open(dest, "wb") as f:
        total = int(r.headers.get("Content-Length") or 0)
        got = 0
        while True:
            chunk = r.read(1 << 20)
            if not chunk:
                break
            f.write(chunk)
            got += len(chunk)
            if total:
                pct = got * 100 // total
                print(f"\r  {pct}%  {got >> 20}MB / {total >> 20}MB", end="", flush=True)
    print(flush=True)
    return dest


def main():
    print("[1/4] 找最新稳定版 ...", flush=True)
    html = get(BASE).decode("utf-8", "replace")
    vers = sorted({v for v in re.findall(r'href="(\d+\.\d+\.\d+)/"', html)},
                  key=lambda v: [int(x) for x in v.split(".")], reverse=True)
    ver = vers[0]
    url = f"{BASE}{ver}/win/x86_64/LibreOffice_{ver}_Win_x86-64.msi"
    print(f"  版本 {ver}\n  {url}", flush=True)

    os.makedirs(DL, exist_ok=True)
    msi = os.path.join(DL, f"LibreOffice_{ver}.msi")
    if os.path.exists(msi) and os.path.getsize(msi) > 100 << 20:
        print("[2/4] MSI 已存在，跳过下载", flush=True)
    else:
        print("[2/4] 下载 ...", flush=True)
        fetch(url, msi)
    print(f"  {os.path.getsize(msi) >> 20} MB", flush=True)

    if os.path.exists(DEST):
        print("[3/4] 目标目录已存在，跳过解包", flush=True)
    else:
        print("[3/4] msiexec /a 解包 ...", flush=True)
        os.makedirs(DEST, exist_ok=True)
        # /a = 管理安装，只展开文件；msiexec 的输出是 GBK，别用默认解码
        r = subprocess.run(["msiexec", "/a", msi, "/qn", f"TARGETDIR={DEST}"],
                           capture_output=True, text=True, encoding="gbk", errors="replace")
        print(f"  exit={r.returncode} {(r.stdout or '').strip()} {(r.stderr or '').strip()}".rstrip(), flush=True)
        if r.returncode != 0:
            print("解包失败（沙箱里 msiexec 会返回 1601，换成普通 shell 再试）", flush=True)
            return 1

    print("[4/4] 找 soffice.exe ...", flush=True)
    for dirpath, _, files in os.walk(DEST):
        if "soffice.exe" in files:
            p = os.path.join(dirpath, "soffice.exe")
            print(f"  {p}", flush=True)
            print(f"\nhta 会自动找到它；也可以用环境变量指定：\n  $env:HTA_SOFFICE=\"{p}\"", flush=True)
            return 0
    print("没找到 soffice.exe", flush=True)
    return 1


if __name__ == "__main__":
    sys.exit(main())