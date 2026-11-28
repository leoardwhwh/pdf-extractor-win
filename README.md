# PDF 个人信息提取工具（Windows 版）

批量从扫描版 PDF（申请表、决定书、卷宗等表格类文档）中识别人员基本信息，
自动汇总成带质量标色的 Excel 表格。

把 zip 压缩包拖进窗口，工具自动解压、并发 OCR 提取 8 个字段：
**姓名 / 身份证号 / 联系电话 / 单位 / 申请人 / 受理时间 / 认定时间 / 认定结论**，
全程本地处理，不上传文档内容。

- OCR 引擎：RapidOCR（本地 CPU 推理，不联网、不上传文档内容）
- 可选：手写电话用视觉大模型精读（需自行配置 API Key，只发送电话那一格截图）
- 支持输入：zip 压缩包（含嵌套 zip、中文文件名）/ 单个 PDF / 文件夹
- 提供 Windows 安装包 / Windows 免安装版 / **Linux 免安装版**（UOS、深度、麒麟、Ubuntu 等均可）
- 字段规则当前针对申请表/决定书类版式优化；其他版式可在 `extract.py` 中
  调整 `FIELDS` 与标签匹配规则扩展

---

## 一、普通用户使用说明

### 安装
**Windows：**
1. 从构建产物下载 `PdfExtractor-Setup.exe`（见下文"如何得到安装包"），双击安装。
2. 安装完成后桌面 / 开始菜单出现 **PDF 个人信息提取工具** 快捷方式。
   （免安装版：解压 `PdfExtractor-portable.zip`，双击里面的 `PdfExtractor.exe`）

**Linux（UOS / 深度 / 麒麟 / Ubuntu 等，免安装）：**
1. 下载构建产物 `PdfExtractor-linux-portable`（tar.gz），解压：
   `tar -xzf PdfExtractor-linux-portable.tar.gz`
2. 进入解压出的 `PdfExtractor/` 目录，双击 **启动工具.sh**（或终端执行 `./启动工具.sh`）。
   在老 glibc 环境（glibc ≥ 2.17）上打包，新老发行版通吃。
3. Linux 上不支持拖拽进窗口，点 **"选择文件…"** 选 zip 即可，其余功能与 Windows 版一致。

### 提取
1. 打开工具，把 zip 压缩包**拖进窗口上方的蓝色区域**（或点"选择文件…"）。
   也可以直接把 zip 拖到桌面的工具图标上，会自动开始处理。
2. 等待进度条走完。进度条按"渲染 / OCR 识别 / 解析"逐页实时推进，
   状态栏显示当前处理到哪个文件的哪一页；日志区逐份显示提取结果。
3. 弹窗提示完成后，点 **"打开 Excel"** 查看结果：
   - `个人信息汇总_xxx.xlsx`：主表 8 字段，有问题的格子标黄/标红；
     第二个工作表"待核对"只列需要人工看的行，附 OCR 证据与电话截图链接。
   - `电话截图/`：每份文档手写电话格的高清截图，供人工核对。
   - `xxx_解压/`：压缩包解出的原始 PDF。
4. 输出默认在压缩包所在目录，可在"参数"区改。

### 可选：手写电话模型精读
本地 OCR 对印刷体几乎全对，但手写号码偶尔认不全。配置后工具会把认不全的
电话截图单独发给视觉模型精读：
1. 点窗口里的 **"模型设置…"**，填入 API Key（如阿里云百炼的 key）、模型名
   （默认 `qwen3.5-ocr`）、接口地址，保存。
2. 配置保存在程序目录 `vl.env`，**只存在本机**。留空 Key 即关闭该功能。

### 参数说明
| 参数 | 默认 | 说明 |
|---|---|---|
| 并发数 | min(8, CPU核数) | 同时处理几份 PDF。每进程约占 200MB 内存；推理线程按并发自动分摊，不会互相抢占 |
| 每份最多 OCR 页数 | 10 | 关键信息一般在前几页，够用 |
| DPI | 200 | 渲染清晰度，手写识别差可试 300 |

---

## 二、如何得到安装包（GitHub Actions 云端构建）

> 您手上没有 Windows 电脑也没关系：GitHub 提供免费的云端 Windows 机器自动打包。
> 全程只需要浏览器，大约 15 分钟。

### 第 1 步：注册 GitHub 账号（已有可跳过）
1. 打开 https://github.com/signup ，用邮箱注册（免费）。
2. 按提示完成邮箱验证、登录。

### 第 2 步：创建仓库
1. 登录后点右上角 **+ → New repository**。
2. Repository name 填 `pdf-extractor-win`；选 **Public**
   （公开仓库 Actions 不限时长；本工程不含任何密钥，可放心公开）。
3. 点 **Create repository**。

### 第 3 步：上传本工程代码
1. 在新仓库页面点 **uploading an existing file**（或 Add file → Upload files）。
2. 把本文件夹（`pdf-extractor-win/`）里的**所有文件和文件夹**拖进上传区：
   `app.py`、`extract.py`、`pipeline.py`、`requirements.txt`、`app.spec`、
   `installer.iss`、`vl.env.example`、`.gitignore`、`README.md`。
3. **关键：workflow 文件建议单独创建**（隐藏文件夹 `.github` 从 Finder 拖上传容易漏）：
   - 回到仓库主页，点 **Add file → Create new file**；
   - 文件名输入 `.github/workflows/build-windows.yml`（输入 `/` 会自动建目录）；
   - 把本目录 `.github/workflows/build-windows.yml` 的内容用文本编辑器打开、
     全部复制粘贴进去；
   - 点 **Commit changes**。
4. 提交后 GitHub 会自动开始构建。

> 注意：**不要上传真实的 `vl.env`**（里面是您的 API Key）。本工程已用
> `.gitignore` 排除它，网页上传时也请只挑上面列出的文件。

### 第 4 步：下载构建产物
1. 点仓库顶部的 **Actions** 标签。
2. 点最新一次 **Build Windows & Linux** 运行记录（绿勾 = 成功，约 5–10 分钟；
   红叉 = 失败，点进去看日志，或把日志发给助手排查）。
3. 页面底部 **Artifacts** 区域有三个下载项：
   - **PdfExtractor-Setup**：Windows 安装包（下载后解压 zip，里面是 Setup.exe）
   - **PdfExtractor-portable**：Windows 免安装版 zip
   - **PdfExtractor-linux-portable**：Linux 免安装版 tar.gz
4. 下载后传到目标电脑安装 / 解压使用。

### 以后改了代码怎么办
在仓库网页上编辑对应文件并 Commit，Actions 会自动重新构建，重复第 4 步下载即可。

---

## 三、开发者说明

### 本地运行（任意平台，需 Python 3.10+）
```bash
pip install -r requirements.txt
python app.py                 # GUI（Windows 上支持拖拽）
python app.py --cli 文档.zip -o 输出目录   # 无界面模式
```

### 本地打包 Windows 版（需 Windows 机器）
```bat
pip install -r requirements.txt pyinstaller
pyinstaller app.spec --noconfirm
:: 免安装版在 dist\PdfExtractor\
:: 安装包（需 Inno Setup 6）：ISCC installer.iss
```

### 代码结构
- `extract.py`：核心提取（OCR、字段抽取、Excel 写出）；macOS 上如有
  `vision_ocr2` 可走 Apple Vision 原生引擎（快一个数量级），否则自动用 RapidOCR
- `pipeline.py`：zip 解压（中文名修复/嵌套/防穿越）+ 并发调度 + 页级进度上报
- `app.py`：tkinter GUI + windnd 拖拽 + 实时进度条 + CLI 入口
- `app.spec` / `installer.iss` / `.github/workflows/build-windows.yml`：打包与 CI
  （Windows job 用 windows-latest + Inno Setup；Linux job 在 manylinux2014 容器内
  打包以保证老 glibc 兼容，依赖钉住 onnxruntime 1.19 / pymupdf 1.24 / opencv 4.10）

### 扩展字段
`extract.py` 顶部 `FIELDS` 定义输出列，`parse()` 内按标签词（如"姓名""身份证号码"）
与版面位置取值。适配新版式时增改标签组与取值规则即可，OCR 与 Excel 层不用动。

### Windows 验收清单
- [ ] 安装 / 解压后双击能打开窗口
- [ ] 拖入 zip 自动解压并开始处理，进度条逐页实时推进、日志正常
- [ ] 完成后 Excel 字段正确，"待核对"表可用
- [ ] 拖 zip 到 exe 图标上能自动处理
- [ ] "模型设置…"填 key 后，手写电话认不全时走模型精读