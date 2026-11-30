# 上传到 GitHub 的方法

本机当前**无法直接推送**（没有安装 git，且访问 github.com 超时），
所以这里准备了一份已经整理好的仓库目录，你按下面任一方式上传即可。

目录：`电缆型号转换工具_github\`（已含 README、.gitignore、源码、截图，**不含**型号数据库和运行时）

---

## 方式一：网页上传（最简单，不用装任何东西）

1. 打开 <https://github.com/new>
2. **Repository name** 填 `cable-model-converter`（或你喜欢的名字）
3. 选择 **Private**（内部工具，建议私有）→ 点 **Create repository**
4. 在仓库页点 **uploading an existing file**
5. 把 `电缆型号转换工具_github\` 里的**所有文件和文件夹**拖进去（含 `.gitignore`、`README.md`、`截图\`）
6. 填一句提交说明，点 **Commit changes**

> 网页上传不会带上隐藏文件 `.gitignore`：如果拖拽没识别，可以在仓库里点
> **Add file → Create new file**，文件名输入 `.gitignore`，把内容粘进去即可。

---

## 方式二：GitHub Desktop（推荐，能持续更新）

1. 安装 <https://desktop.github.com/>
2. 登录你的 GitHub 账号
3. 菜单 **File → Add local repository…**，选择 `电缆型号转换工具_github` 文件夹
   （如果提示“不是 Git 仓库”，点 **create a repository** 即可）
4. 右上角 **Publish repository**：填名称、取消勾选 “Keep this code private” 前先确认是否需要私有
5. 以后改了代码，在 Desktop 里写一句说明点 **Commit to main → Push origin**

---

## 方式三：命令行（装 Git 后）

```bat
:: 1) 安装 Git：https://git-scm.com/download/win
:: 2) 进入目录
cd /d "D:\Documents\Documents\Documents\deepseek-harness\default-workspace\电缆型号转换工具_github"

git init
git add .
git commit -m "feat: 电缆型号转换助手 v1.1"
git branch -M main

:: 3) 先在 GitHub 网页上建一个空仓库，然后：
git remote add origin https://github.com/<你的用户名>/cable-model-converter.git
git push -u origin main
```

如果网络访问 GitHub 慢，可先设代理（按自己的代理端口改）：

```bat
git config --global http.proxy http://127.0.0.1:7897
git config --global https.proxy http://127.0.0.1:7897
```

---

## 注意事项

- **不要把型号数据库、报价格式、报价清单等业务数据上传**（`.gitignore` 已排除 `*.xlsx`、`*.xls`、`红本价格.json`、`用户映射库.json` 等）；
- 想连运行时（44 MB）一起传也可以，但 GitHub 单文件建议 < 100 MB，且不便于版本管理，建议改用 **Release 附件** 上传 zip 包；
- 建议在仓库里补一个 `LICENSE`（如 MIT）再公开。

---

## 如果你希望我直接推上去

把下面这些发我即可（**不要发账号密码**）：

1. 仓库地址（如 `github.com/yourname/cable-model-converter`）与是否私有；
2. 一个 **Personal Access Token**（GitHub → Settings → Developer settings → Personal access tokens → Fine-grained tokens，权限勾选 `Contents: Read and write`）；
3. 确认这台机器能访问 github.com（或告诉我可用的代理端口）。

我会配置 git 环境并完成首次推送。
