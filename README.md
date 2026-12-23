# Word 样式清理工具

一个在本机运行的 Word 文档样式管理工具。它直接处理 `.docx` 中的 OOXML，可预览样式使用情况、删除未使用的样式，或将多种样式批量替换为同类型的目标样式。桌面界面基于 Electron，文档处理使用 Python、Flask 和 lxml。

## 使用方法

1. 启动应用，将 `.docx` 文件拖入窗口，或点击 **选择文档**。工作台会自动分析样式。
2. 在 **可清理** 中勾选要删除的样式，再点击 **清理所选**。程序会自动保护其他保留样式依赖的样式。
3. 如需统一格式，在 **实际使用** 中勾选同类型的源样式，选择目标样式后点击 **执行替换**。可按类型筛选，或搜索名称和样式 ID。
4. 点击 **导出副本** 保存当前结果。需要回退时，可点击 **撤销**。

样式分析覆盖正文、页眉页脚和嵌套表格等文档部分。清理时会考虑样式继承、链接、默认样式及编号引用，以保留仍被依赖的样式。

## 从源码运行

以下命令适用于 Windows PowerShell。请准备 Python 3.12、Node.js 和 pnpm，并确保 `python` 命令指向已安装的解释器。在仓库根目录运行：

```powershell
python -m pip install -r requirements.txt
pnpm install
pnpm start
```

也可以只启动 Python 服务。在仓库根目录运行 `python app.py`，然后在浏览器打开 <http://127.0.0.1:5580>。

## 构建 Windows 便携版

完成上述依赖安装后，在仓库根目录运行：

```powershell
pnpm dist
```

构建脚本先用 PyInstaller 打包 Python 后端，再用 electron-builder 生成 Windows x64 便携版。当前版本的产物位于 `release/Word样式清理工具-1.1.0-便携版.exe`，可直接运行。

## 运行测试

```powershell
python -m pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
```

测试在运行时生成 Word 文档，覆盖样式分析、清理、替换和接口行为。

## 文件处理

应用仅接受 `.docx`。Electron 自动启动仅监听本机随机端口的处理服务，文档在本机处理。单次请求体上限为 250 MiB，DOCX 解压总量上限为 1 GiB。处理结果存放于系统临时目录，有效期为两小时，服务正常退出时清理临时结果。
