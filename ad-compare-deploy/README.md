# 广告测试对比看板（导入版）

不连接任何 XMP / 真实投放平台。上传你的 Excel/CSV，按自定义关键词分组、自定义时间段做对比，并自动生成两张**离线 ECharts 图表**（随导入数据动态重生成）。

## 功能

- 📥 导入 Excel/CSV，或用内置模拟数据演示。
- 🏷️ 自定义对比分组：按「广告系列名」是否包含关键词，把系列分成 A/B/C… 组（内置 VO/AEO、2.5/3.0 一键示例）。
- 📅 自定义时间段：只统计落在所选日期范围内的数据。
- 🎚️ 自选对比指标：原表所有数值列都可勾选；聚合方式可选「算术平均 / 消耗加权平均 / 求和」。
- 🔎 可选筛选：按国家/渠道等任意分类列再切一刀。
- 🟢 着色：每个指标自动判断「越大越好 / 越小越好」，最优组标绿、最差组标红。
- 📈 两张离线 ECharts 图（echarts.min.js 本地打包，无需联网）：
  - **图一 双轴趋势**：每日成本(柱) + 每日 ROI(折线)。
  - **图二 归因对比**：各分组 点击率/次日留存率/25%完播率(柱) + 内部ROI(折线) 双轴，定位 ROI 高低的中间环节。
- 🔄 刷新按钮：改完时间/关键词/指标等维度后，手动点一下才更新整个对比（换数据会自动刷新）。

## 本地运行

```bash
# 在本目录下
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py --server.port 8501
```

打开 http://localhost:8501 即可。默认显示模拟数据；关闭侧边栏「使用内置模拟数据」即可上传自己的文件。

## Excel 格式建议

工具会自动识别列，但建议你的表至少包含：

| 日期 | 广告系列名 | 国家 | 渠道 | 消耗 | 点击率 | 次日留存率 | 25%完播率 | D0 ROI | D7 ROI | D30 ROI | … |
|------|-----------|------|------|------|--------|-----------|---------|--------|--------|---------|---|

- 日期列、广告系列名列、消耗列会按列名自动识别（也支持在「2️⃣ 列设置」里手动改）。
- 其余所有数值列都会出现在「选择对比指标」里，自由勾选。
- `sample_data.xlsx` 是一份与模拟数据同结构的示例文件，可直接上传试用。

## 部署到 Streamlit Community Cloud（推荐，免费）

本文件夹是一个**独立 git 项目**（和父仓库解耦）。部署步骤：

**1. 在 GitHub 新建一个空仓库**（不要勾选 README / .gitignore / license，避免冲突），例如 `ad-compare`。

**2. 在本目录把代码推上去：**

```bash
cd /Users/mac/项目/ad-compare
git remote add origin git@github.com:你的用户名/ad-compare.git   # 或 https 地址
git push -u origin main
```

**3. 打开 https://share.streamlit.io ，点 New app，填：**

| 字段 | 填什么 |
|------|--------|
| Repository | 你刚建的 `ad-compare` 仓库 |
| Branch | `main` |
| Main file path | `app.py` |

requirements.txt 在根目录会被自动识别安装。点 **Deploy**，几分钟即可拿到公网链接。

> 备注：Streamlit 不适合 Vercel（Vercel 是无状态 Serverless、不支持 WebSocket，硬上会断连），所以本平台是首选。本地大 Excel 上传上限在 `.streamlit/config.toml` 里设为 200MB。

## 文件清单

```
ad-compare/
├── app.py                  # 主应用
├── requirements.txt        # Python 依赖
├── sample_data.xlsx        # 示例数据（与模拟数据同结构，可直接上传试用）
├── assets/echarts.min.js   # ECharts 离线包（图表用，随包部署）
├── .streamlit/config.toml  # Streamlit 配置（上传上限/主题）
├── .gitignore              # 排除 .venv / .env / __pycache__
└── README.md
```
