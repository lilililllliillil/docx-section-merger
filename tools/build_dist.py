#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
构建 docx-section-merger 的跨平台可分发 uber-jar。

做法：
  1. 收集 target/classes（本项目编译产物）。
  2. 解包 classpath 文件中的全部 *运行时* 依赖 jar（剔除 JUnit 等测试依赖）。
     classpath 文件路径用环境变量 MERGER_CP 指定（分号分隔、Windows 反斜杠）。
  3. 合并 META-INF/services/*（把各 jar 的 ServiceLoader 声明合并，避免后者覆盖前者）。
  4. 剔除签名文件（META-INF/*.SF/*.RSA/*.DSA/*.EC），因为重新打包会使签名失效。
  5. 写出 dist/docx-section-merger-gui.jar，Manifest 指定 Main-Class=com.docxmerger.Launcher。

产物为单一 jar，Java 字节码跨平台：Windows / macOS / Linux 只要有 JRE 17 即可运行。
依赖 Maven 之外的纯 javac + python，避免在 Git Bash 下 Maven 启动失败的问题。
"""

import os
import sys
import zipfile
import shutil

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CLASSES_DIR = os.path.join(ROOT, "target", "classes")
# 用环境变量指定 classpath 文件（主模块 mvn compile 生成），如 MERGER_CP=C:/tmp/cp.txt
CP_FILE = os.environ.get("MERGER_CP", "")
if not CP_FILE:
    print("[ERROR] 未设置 MERGER_CP（主模块依赖 classpath 文件路径）")
    sys.exit(1)
OUT_DIR = os.path.join(ROOT, "dist")
OUT_JAR = os.path.join(OUT_DIR, "docx-section-merger-gui.jar")
MAIN_CLASS = "com.docxmerger.Launcher"

# 测试/构建期依赖，不打进分发 jar
TEST_MARKERS = ("junit", "opentest4j", "apiguardian", "junit-platform")

# 需要跳过的条目（签名 / 各 jar 自带 manifest）
SKIP_EXACT = ("META-INF/MANIFEST.MF",)
SKIP_PREFIX = ("META-INF/",)


def norm_path(p: str) -> str:
    return p.replace("\\", "/")


def read_classpath():
    with open(CP_FILE, "r", encoding="utf-8") as f:
        raw = f.read().strip()
    jars = []
    for part in raw.split(";"):
        part = part.strip()
        if not part:
            continue
        path = norm_path(part)
        base = os.path.basename(path).lower()
        if any(m in base for m in TEST_MARKERS):
            print("  跳过测试依赖:", os.path.basename(path))
            continue
        if not os.path.exists(path):
            print("  [WARN] 找不到依赖，跳过:", path)
            continue
        jars.append(path)
    return jars


def is_signature(name: str) -> bool:
    low = name.upper()
    return low.endswith(".SF") or low.endswith(".RSA") or low.endswith(".DSA") or low.endswith(".EC")


def build():
    if not os.path.isdir(CLASSES_DIR):
        print("[ERROR] 未找到 target/classes，请先 javac 编译主源码。")
        sys.exit(1)

    jars = read_classpath()
    print("运行时依赖 jar 数:", len(jars))

    # name -> bytes；services 单独合并
    entries = {}
    services = {}  # service_file_name -> list[line]

    def add_bytes(name: str, data: bytes):
        if name not in entries:
            entries[name] = data

    # 1) 本项目 class 优先（理论上不与依赖冲突，但保险）
    for dirpath, _, files in os.walk(CLASSES_DIR):
        for fn in files:
            full = os.path.join(dirpath, fn)
            rel = norm_path(os.path.relpath(full, CLASSES_DIR))
            if rel in SKIP_EXACT:
                continue
            with open(full, "rb") as f:
                add_bytes(rel, f.read())

    # 2) 依赖 jar
    for jar in jars:
        print("  解包:", os.path.basename(jar))
        with zipfile.ZipFile(jar, "r") as z:
            for item in z.infolist():
                name = norm_path(item.filename)
                if name in SKIP_EXACT:
                    continue
                if name.endswith("/"):
                    continue
                if is_signature(name):
                    continue
                data = z.read(item.filename)
                if name.startswith("META-INF/services/"):
                    svc = services.setdefault(name, [])
                    for line in data.decode("utf-8", "ignore").splitlines():
                        line = line.strip()
                        if line and not line.startswith("#") and line not in svc:
                            svc.append(line)
                    continue
                # 其它条目：首个赢（保持 cp.txt 顺序，lite 先于 full，与运行期一致）
                add_bytes(name, data)

    # 3) 写 jar
    os.makedirs(OUT_DIR, exist_ok=True)
    manifest = (
        "Manifest-Version: 1.0\r\n"
        f"Main-Class: {MAIN_CLASS}\r\n"
        "Built-By: docx-section-merger build_dist.py\r\n"
        "\r\n"
    )

    # services 合并后写入
    for svc_name, lines in services.items():
        entries[svc_name] = ("\n".join(lines) + "\n").encode("utf-8")

    print("总条目数:", len(entries))
    with zipfile.ZipFile(OUT_JAR, "w", zipfile.ZIP_DEFLATED) as z:
        # manifest 必须是第一个条目
        z.writestr("META-INF/MANIFEST.MF", manifest)
        for name in sorted(entries.keys()):
            if name == "META-INF/MANIFEST.MF":
                continue
            z.writestr(name, entries[name])

    size_mb = os.path.getsize(OUT_JAR) / (1024 * 1024)
    print("产出:", OUT_JAR)
    print("大小: %.1f MB" % size_mb)


if __name__ == "__main__":
    build()
