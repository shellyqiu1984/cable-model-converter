# -*- coding: utf-8 -*-
"""把仓库目录上传到 GitHub（走 REST API，不需要 git）。

用法：
    python upload_github.py <token> [仓库名] [--public]

- 默认仓库名 cable-model-converter、私有；
- 已存在则复用，已经存在的文件会用最新内容覆盖（自动带 sha）；
- 只上传目录里的普通文件（跳过 .git、__pycache__、runtime、xlsx 业务数据）。
"""
import base64
import json
import mimetypes
import os
import sys
import time
import urllib.error
import urllib.request

API = "https://api.github.com"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKIP_DIRS = {".git", "__pycache__", "runtime", "示例输出", "dist", "build"}
SKIP_EXT = {".xlsx", ".xls", ".xlsm", ".zip"}
SKIP_FILES = {"config.json", "debug.log", "红本价格.json", "用户映射库.json"}


def api(method: str, path: str, token: str, payload=None, tries: int = 3):
    url = path if path.startswith("http") else API + path
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    last = None
    for attempt in range(tries):
        req = urllib.request.Request(url, data=data, method=method)
        req.add_header("Authorization", f"Bearer {token}")
        req.add_header("Accept", "application/vnd.github+json")
        req.add_header("X-GitHub-Api-Version", "2022-11-28")
        req.add_header("User-Agent", "cable-model-converter-uploader")
        if data:
            req.add_header("Content-Type", "application/json")
        try:
            with urllib.request.urlopen(req, timeout=45) as resp:
                body = resp.read().decode("utf-8")
                return resp.status, (json.loads(body) if body.strip() else {})
        except urllib.error.HTTPError as exc:
            body = exc.read().decode("utf-8", "replace")
            try:
                parsed = json.loads(body)
            except Exception:
                parsed = {"message": body}
            if exc.code in (429, 500, 502, 503) and attempt < tries - 1:
                time.sleep(2 * (attempt + 1))
                last = (exc.code, parsed)
                continue
            return exc.code, parsed
        except Exception as exc:          # 网络抖动
            last = (0, {"message": str(exc)})
            if attempt < tries - 1:
                time.sleep(2 * (attempt + 1))
                continue
    return last or (0, {"message": "未知错误"})


def collect_files():
    out = []
    for dirpath, dirs, files in os.walk(ROOT):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
        for name in files:
            if name in SKIP_FILES:
                continue
            ext = os.path.splitext(name)[1].lower()
            if ext in SKIP_EXT:
                continue
            full = os.path.join(dirpath, name)
            rel = os.path.relpath(full, ROOT).replace("\\", "/")
            out.append((rel, full))
    return sorted(out)


def main() -> int:
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    public = "--public" in sys.argv
    if not args:
        print("用法: python upload_github.py <token> [仓库名] [--public]")
        return 2
    token = args[0].strip()
    repo_name = args[1] if len(args) > 1 else "cable-model-converter"

    code, me = api("GET", "/user", token)
    if code != 200:
        print(f"✗ Token 无效或无权限（HTTP {code}）：{me.get('message')}")
        return 1
    owner = me["login"]
    print(f"✓ 已登录：{owner}")

    code, repo = api("POST", "/user/repos", token, {
        "name": repo_name,
        "private": not public,
        "description": "国网报价清单 → 国网型号 / 电子红本型号（江南型号）转换工具",
        "has_issues": True, "has_wiki": False, "auto_init": False,
    })
    if code == 201:
        print(f"✓ 已创建仓库：{repo['html_url']}（{'公开' if public else '私有'}）")
    elif code == 422:
        code2, repo = api("GET", f"/repos/{owner}/{repo_name}", token)
        if code2 != 200:
            print(f"✗ 仓库创建失败：{repo.get('message')}")
            return 1
        print(f"✓ 仓库已存在，直接更新：{repo['html_url']}")
    else:
        print(f"✗ 仓库创建失败（HTTP {code}）：{repo.get('message')}")
        return 1

    branch = repo.get("default_branch") or "main"
    files = collect_files()
    print(f"准备上传 {len(files)} 个文件…")
    ok = fail = 0
    for rel, full in files:
        with open(full, "rb") as fh:
            content = base64.b64encode(fh.read()).decode("ascii")
        payload = {"message": f"add {rel}", "content": content, "branch": branch}
        path = f"/repos/{owner}/{repo_name}/contents/{urllib.request.quote(rel)}"
        c, res = api("GET", path + f"?ref={branch}", token)
        if c == 200:
            payload["sha"] = res["sha"]
            payload["message"] = f"update {rel}"
        c, res = api("PUT", path, token, payload)
        if c in (200, 201):
            ok += 1
            print(f"  ✓ {rel}")
        else:
            fail += 1
            print(f"  ✗ {rel} -> HTTP {c} {res.get('message')}")

    print(f"\n完成：成功 {ok}，失败 {fail}")
    print(f"仓库地址：{repo['html_url']}")
    return 0 if fail == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
