# 工伤认定卷宗提取工具（Windows 版）

把工伤认定卷宗的 **zip 压缩包拖进窗口**，工具自动解压、并发 OCR 提取 8 个字段
（姓名 / 身份证号 / 联系电话 / 单位 / 申请人 / 受理时间 / 认定时间 / 认定结论），
最终生成带质量标色的 Excel 汇总表。

- OCR 引擎：RapidOCR（本地 CPU 推理，不联网、不上传卷宗内容）
- 可选：手写电话用视觉大模型精读（需自行配置 API Key，只发送电话那一格截图）
- 支持输入：zip 压缩包（含嵌套 zip、中文文件名）/ 单个 PDF / 文件夹

---

## 一、普通用户使用说明

### 安装
1. 从构建产物下载 `PdfExtractor-Setup.exe`（见下文"如何得到安装包"），双击安装。
2. 安装完成后桌面 / 开始菜单出现 **工伤认定卷宗提取工具** 快捷方式。
   （免安装版：解压 `PdfExtractor-portable.zip`，双击里面的 `PdfExtractor.exe`）

### 提取
1. 打开工具，把 zip 压缩包**拖进窗口上方的蓝色区域**（或点"选择文件…"）。
   也可以直接把 zip 拖到桌面的工具图标上，会自动开始处理。
2. 等待进度条走完。期间日志区会逐份显示提取结果。
3. 弹窗提示完成后，点 **"打开 Excel"** 查看结果：
   - `工伤认定汇总_xxx.xlsx`：主表 8 字段，有问题的格子标黄/标红；
     第二个工作表"待核对"只列需要人工看的行，附 OCR 证据与电话截图链接。
   - `电话截图/`：每份卷宗手写电话格的高清截图，供人工核对。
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
| 并发数 | min(8, CPU核数) | 同时处理几份 PDF。每进程约占 200MB 内存 |
| 每份最多 OCR 页数 | 10 | 决定书+申请表一般在前几页，够用 |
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
2. 点最新一次 **Build Windows** 运行记录（绿勾 = 成功，约 5–10 分钟；
   红叉 = 失败，点进去看日志，或把日志发给助手排查）。
3. 页面底部 **Artifacts** 区域有两个下载项：
   - **PdfExtractor-Setup**：安装包（下载后解压 zip，里面是 Setup.exe）
   - **PdfExtractor-portable**：免安装版 zip
4. 下载后传到 Windows 电脑安装 / 解压使用。

### 以后改了代码怎么办
在仓库网页上编辑对应文件并 Commit，Actions 会自动重新构建，重复第 4 步下载即可。

---

## 三、开发者说明

### 本地运行（任意平台，需 Python 3.10+）
```bash
pip install -r requirements.txt
python app.py                 # GUI（Windows 上支持拖拽）
python app.py --cli 卷宗.zip -o 输出目录   # 无界面模式
```

### 本地打包 Windows 版（需 Windows 机器）
```bat
pip install -r requirements.txt pyinstaller
pyinstaller app.spec --noconfirm
:: 免安装版在 dist\PdfExtractor\
:: 安装包（需 Inno Setup 6）：ISCC installer.iss
```

### 代码结构
- `extract.py`：核心提取（OCR、字段抽取、Excel 写出），与 Mac 版同源
- `pipeline.py`：zip 解压（中文名修复/嵌套/防穿越）+ 并发调度
- `app.py`：tkinter GUI + windnd 拖拽 + CLI 入口
- `app.spec` / `installer.iss` / `.github/workflows/build-windows.yml`：打包与 CI

### Windows 验收清单
- [ ] 安装 / 解压后双击能打开窗口
- [ ] 拖入 zip 自动解压并开始处理，进度条与日志正常
- [ ] 完成后 Excel 字段与 Mac 版结果一致，"待核对"表可用
- [ ] 拖 zip 到 exe 图标上能自动处理
- [ ] "模型设置…"填 key 后，手写电话认不全时走模型精读