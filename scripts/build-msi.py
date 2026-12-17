#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
把 publish 出来的目录打成 Windows 安装包（MSI）。

    python scripts/build-msi.py --source artifacts/dist/hta-0.9.0-win-x64 --out artifacts/dist/hta-0.9.0.msi

为什么用 Python 的 msilib：本机没有 Inno Setup / WiX / NSIS，NuGet 也出不去网。
msilib 是 CPython 3.12 自带的老模块（3.13 起移除），能直接生成 MSI 数据库和海量 cabinet。

约定：
- 用户级安装，装到 %LocalAppData%\\hta\\app（与 `hta install` 完全一致），不需要管理员。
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

try:
    import msilib
    from msilib import schema, sequence
except ImportError:  # pragma: no cover - 仅在 3.13+ 上出现
    sys.exit("需要 Python 3.12（自带 msilib）；本机的 3.13 已移除该模块。用 D:\\python\\python312\\python.exe")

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


def dir_id(rel):
    if not rel:
        return "AppDir"
    return msilib.make_id("D_" + rel.replace(os.sep, "_"))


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
        if rel:
            parent = dir_id(os.path.dirname(rel)) if os.path.dirname(rel) else "AppDir"
            msilib.add_data(db, "Directory", [(dir_id(rel), parent, os.path.basename(rel))])

    msilib.add_data(db, "Property", [
        # 用户级安装：文件进 %LOCALAPPDATA%，追加用户 PATH；管理员账户下 MSI 会把卸载项登记到机器级，文件仍是当前用户的。
        ("ALLUSERS", "2"),
        ("MSIINSTALLPERUSER", "1"),
        ("ARPNOMODIFY", "1"),
        ("ARPCOMMENTS", "命令行式自动化宿主；装完在新终端里跑 hta doctor"),
    ])

    # 每个目录一个组件，keyfile 取该目录第一个文件；hta.exe 所在目录的组件优先认它
    cab = msilib.CAB("HTA.cab")
    components = {}
    files_table = []
    for rel in sorted(dirs):
        entries = [(f, n) for (f, r, n) in collect_files(source) if r == rel]
        if not entries:
            continue
        comp = msilib.make_id("C_" + (rel or "root"))
        key = None
        if rel == "" and any(n.lower() == "hta.exe" for _f, n in entries):
            key = msilib.make_id("hta.exe")
        guid = "{%s}" % uuid.uuid5(PRODUCT_CODE_NS, f"comp-{rel}")
        msilib.add_data(db, "Component", [(comp, guid.upper(), dir_id(rel), 256, None, key)])
        msilib.add_data(db, "FeatureComponents", [("DefaultFeature", comp)])
        components[rel] = comp
        for full, name in entries:
            logical = msilib.make_id((rel.replace(os.sep, "_") + "_" if rel else "") + name)
            seq, logical = cab.append(full, name, logical)
            size = os.path.getsize(full)
            files_table.append((logical, comp, name, size, None, None, 0, seq))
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
