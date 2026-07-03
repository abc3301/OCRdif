# OCRdif

本项目是一个 Gradio 版本地化文档 OCR 与文本差异对比工作台原型，按 `SPEC.md`、`ACCEPTANCE.md` 和参考截图实现。

## 安装

```powershell
.\install.bat
```

## 启动

```powershell
.\start.bat
```

启动后访问：

```text
http://127.0.0.1:7860
```

## 已实现

- Gradio Blocks 工作台。
- 深色 UI、橙色品牌栏、左侧任务栏、中央双文档预览、右侧差异分析与高级配置。
- 文件 A / 文件 B 上传、最大转换页数、OCR 语言、OCR 模式、忽略项、空格检测、特殊字符配置。
- 任务阶段展示：准备请求、检查服务、提交任务、排队、解析中、整理输出、下载结果、完成。
- 结果 JSON 下载。

## 说明

当前版本提供可运行的 Gradio UI，并用本地文本抽取与规则对比模拟 OCR 结果。后续可接入 `detAndRecOnnxUse.py`、`models/` 和真实 PDF/图片转换流程。
