"""Download a .NET SDK into .tools\\dotnet without relying on a system installer.

Uses Python's urllib (OpenSSL), so it works even when the machine's Schannel /
curl stack is unhappy. scripts\\build.ps1 and friends pick this SDK up first;
a system-wide SDK on PATH still works as a fallback.

Usage: python install_dotnet.py [channel]        # channel defaults to 10.0
"""
import json
import os
import sys
import tempfile
import urllib.request
import zipfile

UA = {"User-Agent": "hta-setup/0.1"}
INDEX = "https://dotnetcli.blob.core.windows.net/dotnet/release-metadata/releases-index.json"


def get(url, timeout=120):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def download(url, dest, timeout=900):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout) as r, open(dest, "wb") as f:
        total = int(r.headers.get("Content-Length") or 0)
        got = 0
        step = 0
        while True:
            chunk = r.read(1 << 20)
            if not chunk:
                break
            f.write(chunk)
            got += len(chunk)
            pct = (got * 100 // total) if total else 0
            if pct >= step + 10:
                step = pct - pct % 10
                print(f"  {pct}%  {got >> 20}MB / {total >> 20}MB", flush=True)
    return dest


def main():
    want = sys.argv[1] if len(sys.argv) > 1 else "10.0"

    print("[1/4] 读取发布索引 ...", flush=True)
    idx = json.loads(get(INDEX))
    chans = [c for c in idx["releases-index"] if c.get("release-type") == "lts"]
    if want:
        chans = [c for c in chans if c["channel-version"] == want]
    if not chans:
        if sys.argv[1:]:
            print(f"找不到通道 {want}", flush=True)
            return 1
        print(f"找不到通道 {want}，退回最新 LTS 通道", flush=True)
        chans = [c for c in idx["releases-index"] if c.get("release-type") == "lts"]
        if not chans:
            print("发布索引里没有 LTS 通道", flush=True)
            return 1
    chans.sort(key=lambda c: [int(x) for x in c["channel-version"].split(".")], reverse=True)
    ch = chans[0]
    channel = ch["channel-version"]
    print(f"  通道 {channel}（{ch.get('support-phase')}，最新 {ch.get('latest-release')}）", flush=True)

    print("[2/4] 读取该通道明细，定位 win-x64 SDK ...", flush=True)
    rel = json.loads(get(ch["releases.json"]))
    sdk = None
    for release in rel["releases"]:
        for s in release.get("sdks", []):
            if s.get("version", "").startswith(channel + "."):
                sdk = s
                break
        if sdk:
            break
    if sdk is None:
        print("找不到 SDK 条目", flush=True)
        return 1
    files = {}
    for f in sdk.get("files", []):
        rid = f.get("rid") or f.get("name", "").replace(f"dotnet-sdk-{sdk['version']}-", "").replace(".zip", "")
        files[rid] = f.get("url")
    url = files.get("win-x64")
    if not url:
        print("SDK 条目里没有 win-x64 包", list(files), flush=True)
        return 1
    print(f"  SDK {sdk['version']}", flush=True)
    print(f"  {url}", flush=True)

    root = os.environ.get("DOTNET_TARGET") or os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), ".tools", "dotnet"
    )
    os.makedirs(root, exist_ok=True)
    dest = os.path.join(tempfile.gettempdir(), f"dotnet-sdk-{sdk['version']}-win-x64.zip")

    if os.path.exists(dest) and os.path.getsize(dest) > 0:
        print(f"[3/4] 复用已下载的包 {dest}（{os.path.getsize(dest) >> 20}MB）", flush=True)
    else:
        print("[3/4] 下载 ...", flush=True)
        download(url, dest)
        print(f"  完成 {os.path.getsize(dest) >> 20}MB", flush=True)

    print(f"[4/4] 解压到 {root} ...", flush=True)
    with zipfile.ZipFile(dest) as z:
        z.extractall(root)
    print("  解压完成", flush=True)

    exe = os.path.join(root, "dotnet.exe")
    print("  dotnet:", exe, "存在" if os.path.exists(exe) else "缺失", flush=True)
    sdk_dir = os.path.join(root, "sdk")
    print("  sdk:", sorted(os.listdir(sdk_dir)) if os.path.isdir(sdk_dir) else "缺失", flush=True)
    print("DONE " + exe, flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())