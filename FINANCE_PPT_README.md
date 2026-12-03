# 金融入门与理性决策 PPT

本项目新增了一个面向金融初学者的中文 PowerPoint 生成脚本，包含 10 页：金融的作用、金融体系、常见金融工具、复利、风险收益、个人财务管理、利率传导及金融防骗等。

## 生成 PPTX

```bash
pip install -r requirements-finance-ppt.txt
python finance_presentation.py
```

运行后将在当前目录生成 `金融入门与理性决策.pptx`。演示文稿使用深蓝配色，中文字体优先设为 Microsoft YaHei；若本机没有该字体，PowerPoint 会使用可用字体替代。

> 内容用于金融知识普及，不构成投资、税务或法律建议。文中的复利数字为假设性数学示例，并非收益预测。
