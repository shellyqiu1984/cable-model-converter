# -*- coding: utf-8 -*-
"""把完整程序包（含 runtime + exe 的 zip）作为 Release 附件上传到 GitHub。

用法：
    python upload_release.py <token> <zip路径> [tag]

- 仓库固定为 shellyqiu1984/cable-model-converter（可用环境变量 GH_REPO 覆盖）；
- tag 默认从 zip 文件名里的版本号取（如 电缆型号转换工具_v1.1.zip → v1.1）；
- 同名附件已存在时先删除再上传，便于反复更新。
"""
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request

API = "https://api.github.com"
UPLOADS = "https://uploads.github.com"
OWNER = os.environ.get("GH_OWNER", "shellyqiu1984")
REPO = os.environ.get("GH_REPO", "cable-model-converter")


def api(method, url, token, payload=None, raw=None, content_type=None):
    data = None
    if payload is not None:
        data = json.dumps(payload).encode("utf-8")
    elif raw is not None:
        data = raw
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Authorization", "Bearer " + token)
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("User-Agent", "cable-release-uploader")
    if payload is not None:
        req.add_header("Content-Type", "application/json")
    elif content_type:
        req.add_header("Content-Type", content_type)
    try:
        with urllib.request.urlopen(req, timeout=600) as resp:
            body = resp.read().decode("utf-8")
            return resp.status, (json.loads(body) if body.strip() else {})
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", "replace")
        try:
            return exc.code, json.loads(body)
        except Exception:
            return exc.code, {"message": body}


def main() -> int:
    if len(sys.argv) < 3:
        print("用法: python upload_release.py <token> <zip路径> [tag]")
        return 2
    token, zip_path = sys.argv[1].strip(), sys.argv[2]
    if not os.path.exists(zip_path):
        print("找不到文件:", zip_path)
        return 2
    src_name = os.path.basename(zip_path)
    m = re.search(r"v?(\d+\.\d+)", src_name)
    tag = sys.argv[3] if len(sys.argv) > 3 else ("v" + m.group(1) if m else "v1.0")
    # 附件名用纯 ASCII：中文名会被 GitHub 截断成 “_v1.3.zip”
    name = f"cable-model-converter-{tag}-win64.zip"
    size = os.path.getsize(zip_path)
    print(f"文件: {name}（{size/1024/1024:.1f} MB）| tag: {tag}")

    # 1) 建/取 release
    code, rel = api("GET", f"{API}/repos/{OWNER}/{REPO}/releases/tags/{tag}", token)
    if code == 200:
        print("✓ Release 已存在，复用:", rel["html_url"])
    else:
        body = (f"电缆型号转换助手 {tag}\n\n"
                "国网报价清单 → 国网型号 / 电子红本型号（江南型号）转换工具。\n\n"
                "- 解压后双击 `电缆型号转换助手.exe` 即可运行（自带 Python 运行库，无需安装）\n"
                "- 型号数据库等业务数据不在包内，请放到程序目录或用「导入数据库」选择\n")
        code, rel = api("POST", f"{API}/repos/{OWNER}/{REPO}/releases", token, {
            "tag_name": tag, "name": f"{tag}", "body": body,
            "draft": False, "prerelease": False,
        })
        if code not in (200, 201):
            print(f"✗ 创建 Release 失败（HTTP {code}）: {rel.get('message')}")
            return 1
        print("✓ 已创建 Release:", rel["html_url"])

    # 2) 同名附件先删掉
    for asset in rel.get("assets", []):
        if asset["name"] == name:
            api("DELETE", f"{API}/repos/{OWNER}/{REPO}/releases/assets/{asset['id']}", token)
            print("  已删除旧附件:", name)

    # 3) 上传
    print("上传中，请稍候…")
    with open(zip_path, "rb") as fh:
        raw = fh.read()
    url = (f"{UPLOADS}/repos/{OWNER}/{REPO}/releases/{rel['id']}/assets"
           f"?name={urllib.parse.quote(name)}")
    code, asset = api("POST", url, token, raw=raw, content_type="application/zip")
    if code not in (200, 201):
        print(f"✗ 上传失败（HTTP {code}）: {asset.get('message')}")
        return 1
    print("✓ 上传完成")
    print("  大小:", round(asset["size"] / 1024 / 1024, 1), "MB")
    print("  下载:", asset["browser_download_url"])
    print("  Release:", rel["html_url"])
    return 0


if __name__ == "__main__":
    sys.exit(main())
