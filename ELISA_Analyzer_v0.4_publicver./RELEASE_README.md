# V0.4.0 双平台构建准备包（待目标系统验收）

保留原 V0.4 的 engine.py、excel_import.py、batch.py、server.py；原始 V0.4 ZIP 单独归档。新增本地启动窗口、随机回环端口、退出控制和 GitHub Actions。内嵌演示及自动化测试数据为人工构造，不附带真实实验文件或历史验证结果。保留可配置的毒型别名、鼠号及颜色兼容规则。

## 构建
将本目录（包括隐藏的 .github 文件夹）作为 Git 仓库根目录，创建 GitHub 仓库（确认公开授权后可选 Public）并推送。不要放入真实实验数据。Actions → ELISA Analyzer portable builds → Run workflow。两个系统分别执行单元测试、HTTP 冒烟测试、打包、打包后冒烟测试，成功后下载各自 artifact；解压外层下载包得到分发 ZIP。私有仓库构建可能消耗账号 Actions 额度。请确认目标 Windows 为 x64、Mac 为 Apple Silicon。

在本机源代码运行：`python -m pip install -r requirements-lock.txt`，`python launcher.py`。本机需 Python 和 Tk。`python launcher.py --self-test` 不打开 GUI。

## 验收
必须在实际 Windows 和 Mac 测试启动、退出、离线 Excel 导入、粘贴 OD、观察孔、导出及历史结果。此包未进行平台原生构建、代码签名或公证。待通过验收后打 Git 标签 v0.4.0。若 GitHub 构建失败，检查 Actions 日志，不要分发失败构建。
