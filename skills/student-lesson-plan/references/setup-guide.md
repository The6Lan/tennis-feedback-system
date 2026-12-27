# 学员版教案 · 环境与配置指南

本 Skill 只依赖两样本地环境：Python 3.9+ 和 python-docx。不联网、不需要账号、不涉及任何密钥或 Token。

## 依赖一览

| id | 依赖 | 是否必需 | 支撑功能 | 缺失时 |
|---|---|---|---|---|
| `python-runtime` | Python 3.9 及以上 | 必需 | 生成 docx（运行 `scripts/build_student_docx.py`、`scripts/check_environment.py`） | 环境检查返回 needs_setup，只能在对话里输出文字版教案 |
| `python-docx` | python-docx 1.0 及以上（本机实测 1.2.0） | 必需 | 排版生成 .docx（字体、表格、高亮框、页码） | 环境检查返回 needs_setup，只能在对话里输出文字版教案 |

不需要登录，不涉及账号、权限申请、凭据存储、轮换或撤销。若以后在本文件里出现任何账号类依赖，必须补充：官方登录网址、登录后页面路径、最小权限、凭据存储位置（不放源码和对话）、验证方式、轮换与撤销入口、核验日期。

## 环境检查怎么跑

```bash
python3 <skill目录>/scripts/check_environment.py
```

- 只读检查，不安装、不登录、不联网、不输出凭据。
- 输出 JSON：`status` 为 `ready` / `partial` / `needs_setup` / `unavailable` 之一。
- 只看单个功能时加 `--capability 生成docx`；不传则检查全部依赖。
- 返回码：0 表示 ready 或 partial；非 0 表示 needs_setup 或 unavailable。

| 状态 | 含义 | 下一步 |
|---|---|---|
| ready | Python 与 python-docx 都可用 | 直接生成，不再展示安装步骤 |
| partial | 核心可用、可选能力缺失（当前两个必需项都齐时才会出现） | 照常生成并说明受影响能力 |
| needs_setup | 缺 Python 3.9+ 或 python-docx | 只按下面缺失的那一节操作，装好后重跑检查 |
| unavailable | 版本不兼容或检查脚本自身报错 | 看报错里的 detail，修好后重跑 |

## python-runtime（Python 3.9+）

- 用途：运行生成脚本与环境检查脚本。
- 官方主页：https://www.python.org/
- 官方文档：https://docs.python.org/3/
- 官方下载：https://www.python.org/downloads/
- 验证：`python3 --version`，确认版本号不低于 3.9。
- macOS 一般已自带 python3；版本不够就按上图官网下载安装。
- 安全：只检查解释器版本，不读取凭据、不联网、不自动安装。

## python-docx

- 用途：生成 .docx 文档。
- 官方主页：https://python-docx.readthedocs.io/en/latest/
- 官方文档：https://python-docx.readthedocs.io/en/latest/
- 官方下载（PyPI）：https://pypi.org/project/python-docx/

安装步骤：

1. 执行 `python3 -m pip install --user python-docx`（装在当前用户目录，不用 sudo）。
2. 如果提示 `externally-managed-environment`，改用虚拟环境：

   ```bash
   python3 -m venv ~/.workbuddy/venvs/student-lesson
   source ~/.workbuddy/venvs/student-lesson/bin/activate
   pip install python-docx
   ```

   之后用这个环境里的 python 运行 `scripts/check_environment.py` 与 `scripts/build_student_docx.py`。
3. 验证：`python3 -c "import docx; print(docx.__version__)"`，能打印出版本号即可。
4. 重跑环境检查，`docx-module` 变成 ready 后再生成文档。

## 查不到或报错时怎么恢复

| 现象 | 含义 | 处理 |
|---|---|---|
| `needs_setup`，checks 里 `python-version` missing | 没有 python3 或版本低于 3.9 | 按 python-runtime 一节安装后重跑检查 |
| `needs_setup`，checks 里 `docx-module` missing | python-docx 未安装 | 按 python-docx 一节安装后重跑检查 |
| `needs_setup`，checks 里 `python-version` unavailable | 版本不兼容 | 升级 Python 到 3.9 以上 |
| 检查脚本自身报 `manifest_error` | 依赖清单损坏 | 恢复 `skill-dependencies.json` 后重跑 |
| 生成脚本报 `缺少 python-docx` | 装在了别的 Python 环境里 | 用装了 python-docx 的那个 python 解释器运行脚本 |
| 生成脚本报 `lesson.json 校验失败，共 N 处问题` | 内容格式不符合字段规则 | 按提示逐条改 lesson.json 再重跑，不要绕过校验 |

用户暂时不想装或装不上时：按依赖清单里的降级说明，在对话里给出五大块完整文字版教案，并标注“未生成 docx 文件”，不假装已经生成文件。

## 不需要的东西（避免误装）

- 不需要腾讯文档或其他在线服务账号。
- 不需要联网（除上面几个网址外，本 Skill 运行时全程离线）。
- 不需要 Node、Git 或额外 CLI 工具。

核验日期：2026-12-26（以上网址均已核对可访问）。
