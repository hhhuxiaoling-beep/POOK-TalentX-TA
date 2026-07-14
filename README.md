# AI招聘管理平台

这是一个基于 Streamlit 的招聘管理工作台原型，支持岗位需求管理、按岗位批量上传简历、自动提取候选人姓名、生成简历匹配度评分和推荐结论。

## 功能

- 总览：查看岗位总数、招聘中岗位、候选人数、平均匹配度和推荐结果分布。
- 岗位需求管理：招聘负责人可自行创建和维护岗位、JD、任职要求、薪资范围、招聘人数、优先级和状态。
- 简历批量上传与评估：按岗位上传 PDF、DOCX、TXT、MD 简历，系统保存文件并生成候选人评估。
- 候选人库：查看、筛选、下载候选人评估结果，并维护候选人招聘阶段。
- 简历下载：按岗位打包下载已上传简历。

## 评估口径

当前版本支持三种评估方式：

1. 配置 `DEEPSEEK_API_KEY` 后，可使用 DeepSeek 模型基于 JD 与简历生成结构化评估。
2. 配置 `OPENAI_API_KEY` 后，可使用 OpenAI 模型作为主评估或备用评估。
3. 未配置 Key 或 API 调用失败时，自动使用本地规则评分兜底，保证系统可继续运行。

系统会综合岗位 JD、任职要求、候选人经历、关键技能、硬性要求缺口和风险点计算 0-100 分，并输出：

- 候选人姓名
- 核心优势
- 主要风险
- 评估摘要
- 匹配度评分
- 推荐结论：强烈推荐 / 推荐 / 待定 / 不推荐

每条候选人记录会显示“评估方式”，用于区分 `DeepSeek`、`OpenAI` 与 `规则评分`。

## Streamlit Cloud Secrets

在 Streamlit Cloud 应用的 `Settings -> Secrets` 中配置：

```toml
AI_PROVIDER = "deepseek"

DEEPSEEK_API_KEY = "你的 DeepSeek API Key"
DEEPSEEK_MODEL = "deepseek-chat"

OPENAI_API_KEY = "你的 OpenAI API Key"
OPENAI_MODEL = "gpt-4o-mini"
```

`AI_PROVIDER` 可填写 `deepseek` 或 `openai`。DeepSeek 和 OpenAI 任意一个可用即可；如果主供应商失败，系统会自动尝试备用供应商，再回到规则评分。

如果页面仍显示规则评分，请检查：

- Secrets 是否保存后重启应用。
- Secrets 是否写成上面的 TOML 格式，Key 两边有英文双引号。
- `requirements.txt` 是否已成功安装 `openai`。
- 上传的简历是否能提取文本；扫描版 PDF 或图片版简历可能无法进入 AI 评估。
- 候选人表里的“评估方式”会显示规则评分原因。

## 本地运行

```bash
pip install -r requirements.txt
streamlit run app.py
```

## 数据位置

- `data/jobs.csv`：岗位台账
- `data/candidates.csv`：候选人台账和评估结果
- `data/resumes/`：按岗位和日期保存的简历文件

以上文件均为本地存储，可在页面中下载 CSV 或 ZIP 简历包。
