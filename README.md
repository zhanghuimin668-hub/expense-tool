# 报销单自动填写工具（expense-tool）

一个基于 Streamlit 的桌面小工具：上传 PDF 发票 → 自动识别并分类（酒店 / 交通）→ 填入 Excel 报销模板 → 导出 `报销明细_已填.xlsx`。

## 功能

- 批量上传 PDF 发票，自动提取金额、日期、城市等关键信息
- 按「酒店」与「交通费」自动归类，填充到差旅费报销单模板的对应区域
- 一键导出已填写的 Excel，省去手工抄录

## 技术栈

- Python 3
- Streamlit（界面）
- pdfplumber（PDF 文本提取）
- openpyxl（Excel 读写）

## 目录结构

```
app.py            主程序（Streamlit 应用）
报销工具.spec      PyInstaller 打包配置
启动工具.bat       本地启动脚本
build/ dist/        PyInstaller 构建产物（已忽略，不入库）
```

## 本地运行

```bash
pip install streamlit pdfplumber openpyxl
streamlit run app.py
```

## 打包为 exe

```bash
pyinstaller 报销工具.spec
```

产物位于 `dist/`（运行时生成，已加入 `.gitignore`）。
