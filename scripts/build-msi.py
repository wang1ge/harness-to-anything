#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
把 publish 出来的目录打成 Windows 安装包（MSI）。

    python scripts/build-msi.py --source artifacts/dist/hta-0.9.0-win-x64 --out artifacts/dist/hta-0.9.0.msi

为什么用 Python 的 msilib：本机没有 Inno Setup / WiX / NSIS，NuGet 也出不去网。
msilib 是 CPython 3.12 自带的老模块（3.13 起移除），能直接生成 MSI 数据库和海量 cabinet。

约定：
- 用户级安装，装到 %LocalAppData%\\hta\\app（与 `hta install` 完全一致），不需要管理员。
- 发布目录里的 apps\\<id>\\ 装到 %LocalAppData%\\hta\\apps，与 `hta install` 的去处一致。
- 安装时把 app 目录追加进**当前用户**的 PATH，卸载时删掉。
- 开始菜单建一个「HTA」快捷方式。
- 卸载信息写进「应用和功能」，卸载后文件由 MSI 自己删。
- 版本升级不靠 MSI 覆盖安装，靠 `hta upgrade`；这里只做首次安装与卸载。
"""
import argparse
import os
import sys
import uuid
import warnings

warnings.simplefilter("ignore", DeprecationWarning)

# CI 的 stdout 是 cp1252，中文 print 会 UnicodeEncodeError；统一按 UTF-8 输出。
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):  # 被重定向成非 TextIOWrapper 时没有这个方法
        pass

try:
    import msilib
    from msilib import schema, sequence
except ImportError:  # pragma: no cover - 仅在 3.13+ 上出现
    sys.exit("需要 Python 3.12（自带 msilib）；3.13 起该模块已移除，请用 Python 3.12 运行本脚本。")

PRODUCT_NAME = "HTA"
MANUFACTURER = "HTA Project"
# 固定不变：所有版本共用，将来真要做 MSI 覆盖升级时靠它对上旧版本。
UPGRADE_CODE = "{7E2A6C1B-5C55-4B7E-9E42-2B0F6C3A8D11}"
PRODUCT_CODE_NS = uuid.UUID("6f1f7c2e-2c8b-4e0a-9a3d-0d1c4b5e6f70")


def rows_for_directories():
    return [
        ("TARGETDIR", None, "SourceDir"),
        ("LocalAppDataFolder", "TARGETDIR", "."),
        ("HtaDir", "LocalAppDataFolder", "hta"),
        ("AppDir", "HtaDir", "app"),
        ("AppsDir", "HtaDir", "apps"),
        ("ProgramMenuFolder", "TARGETDIR", "."),
        ("HtaMenu", "ProgramMenuFolder", "HTA"),
    ]


def collect_files(source):
    """返回 [(绝对路径, 相对目录, 文件名)]；空目录跳过。"""
    found = []
    for root, _dirs, names in os.walk(source):
        rel = os.path.relpath(root, source)
        rel = "" if rel == "." else rel
        for name in sorted(names):
            found.append((os.path.join(root, name), rel, name))
    return found


def _parts(rel):
    return [part for part in rel.replace("\\", "/").split("/") if part]


def dir_id(rel):
    """相对路径 → Directory 表的 Id。apps\\<id>\\… 这段挂到 AppsDir 下面。"""
    parts = _parts(rel)
    if not parts:
        return "AppDir"
    if parts[0] == "apps":
        return "AppsDir" if len(parts) == 1 else msilib.make_id("D_apps_" + "_".join(parts[1:]))
    return msilib.make_id("D_" + "_".join(parts))


def parent_id(rel):
    parts = _parts(rel)
    if not parts:
        return None
    if parts[0] == "apps":
        return "AppsDir" if len(parts) == 1 else dir_id("/".join(parts[:-1]))
    return "AppDir" if len(parts) == 1 else dir_id("/".join(parts[:-1]))


def main():
    ap = argparse.ArgumentParser(description="把 publish 目录打成用户级 MSI")
    ap.add_argument("--source", required=True, help="publish 出来的目录（里面有 hta.exe）")
    ap.add_argument("--out", required=True, help="要生成的 .msi 路径")
    ap.add_argument("--version", default="", help="版本号；默认读 hta.dll 的? 不读，默认 0.9.0")
    ap.add_argument("--product-code", default="", help="指定 ProductCode（同一个包重装要复用）")
    ap.add_argument("--env-name", default="PATH", help="要追加的 PATH 变量名（测试时可换）")
    ap.add_argument("--env-value", default="[~];[AppDir]",
                    help="写入的值；[~] 由 MSI 展开成该变量原有的值，所以这里是「原值;新目录」")
    ap.add_argument("--env-attr", type=int, default=1,
                    help="Environment.Attributes；1=设置（配合 [~] 即追加），2=写系统变量")
    args = ap.parse_args()

    source = os.path.abspath(args.source)
    if not os.path.isdir(source):
        sys.exit(f"源目录不存在：{source}")
    if not os.path.isfile(os.path.join(source, "hta.exe")):
        sys.exit(f"源目录里没有 hta.exe：{source}（先跑 scripts/publish.ps1）")

    version = args.version or "0.9.0"
    product_code = (args.product_code or "{%s}" % uuid.uuid5(PRODUCT_CODE_NS, "hta-" + version)).upper()
    out = os.path.abspath(args.out)
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)

    # msilib 自带的 schema 是 MSI 1.x 的表结构：Environment 少了第 5 列 Attributes。
    # 在建库之前补上（否则 PATH 追加写不进去），类型与其它表的 Attributes 一致（SHORT）。
    if max(index for index, _name, _type in schema.Environment.fields) < 5:
        schema.Environment.add_field(5, "Attributes", 1282)

    db = msilib.init_database(out, schema, PRODUCT_NAME, product_code, version, MANUFACTURER)
    msilib.add_tables(db, sequence)
    feature = msilib.Feature(db, "DefaultFeature", "HTA", "自动化宿主：命令行、应用适配层与常驻守护进程", 1)
    feature.set_current()

    msilib.add_data(db, "Directory", rows_for_directories())

    # 目录表：源目录里的子目录也要登记，文件才有地方放
    dirs = {""}
    for _full, rel, _name in collect_files(source):
        if rel:
            dirs.add(rel)
    for rel in sorted(dirs):
        if not rel or rel.replace(os.sep, "/") == "apps":
            continue  # AppDir / AppsDir 已在 rows_for_directories 里登记
        msilib.add_data(db, "Directory", [(dir_id(rel), parent_id(rel), os.path.basename(rel))])

    msilib.add_data(db, "Property", [
        # 用户级安装：文件进 %LOCALAPPDATA%，追加用户 PATH；管理员账户下 MSI 会把卸载项登记到机器级，文件仍是当前用户的。
        ("ALLUSERS", "2"),
        ("MSIINSTALLPERUSER", "1"),
        ("ARPNOMODIFY", "1"),
        ("ARPCOMMENTS", "命令行式自动化宿主；装完在新终端里跑 hta doctor"),
    ])

    # 每个目录一个组件，KeyPath 取该目录里的第一个文件（根目录优先认 hta.exe，快捷方式靠它定位）
    cab = msilib.CAB("HTA.cab")
    components = {}
    files_table = []
    all_files = collect_files(source)
    for rel in sorted(dirs):
        entries = sorted(((f, n) for (f, r, n) in all_files if r == rel), key=lambda e: e[1].lower())
        if not entries:
            continue
        prefix = "_".join(_parts(rel))
        comp = msilib.make_id("C_" + (prefix or "root"))
        rows = []
        keys = {}
        for full, name in entries:
            logical = msilib.make_id((prefix + "_" if prefix else "") + name)
            seq, logical = cab.append(full, name, logical)
            rows.append((logical, comp, name, os.path.getsize(full), None, None, 0, seq))
            keys[name.lower()] = logical
        key = keys.get("hta.exe") if rel == "" else None
        if key is None:
            key = rows[0][0]
        guid = "{%s}" % uuid.uuid5(PRODUCT_CODE_NS, f"comp-{_parts(rel)}")
        msilib.add_data(db, "Component", [(comp, guid.upper(), dir_id(rel), 256, None, key)])
        msilib.add_data(db, "FeatureComponents", [("DefaultFeature", comp)])
        components[rel] = comp
        files_table.extend(rows)
    msilib.add_data(db, "File", files_table)

    app_comp = components.get("") or next(iter(components.values()))
    # [~] 是 MSI 的「变量原值」占位符：写出来的值是「原 PATH;安装目录」，卸载时按安装前的值还原。
    msilib.add_data(db, "Environment", [
        (args.env_name, args.env_name, args.env_value, app_comp, args.env_attr),
    ])
    msilib.add_data(db, "Shortcut", [
        # Target 列是「属于哪个功能」，真正的目标文件由组件的 KeyPath 决定。
        ("HTALnk", "HtaMenu", "HTA", app_comp, "DefaultFeature", "", "HTA 命令行与守护进程",
         None, None, None, 3, "[AppDir]"),
    ])
    cab.commit(db)
    db.Commit()
    print(f"生成 {out}")
    print(f"  产品：{PRODUCT_NAME} {version}")
    print(f"  ProductCode：{product_code}")
    print(f"  文件：{len(files_table)} 个，{len(components)} 个组件")
    return 0


if __name__ == "__main__":
    sys.exit(main())
