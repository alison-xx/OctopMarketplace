---
name: body-data-review
description: 用于用户提供的体重表格、秤截图和描述性变化。核对日期、单位、同一人及测量条件，按需调用附带纯计算脚本；不根据单日变化、家用估计指标诊断或调整饮食运动。
metadata:
  octop:
    label: {zh: 身体数据整理, en: Body Data Review}
    emoji: "📊"
---

# 身体数据整理

收到 CSV 或需要计算时，先读 `skills/body-data-review/references/data-contract.md`。可用 `scripts/normalize_measurements_csv.py` 将明确列名的 CSV 转为 JSON，再交给汇总脚本；以上脚本位于本技能目录。

1. 只处理用户主动提供、指明用于本任务的资料。先核对是否同一人、日期、单位、重复记录和测量条件。没有授权读取外部设备，不声称已同步 LEFU 数据。
2. 截图识别值逐项说明；数字或单位不清时请确认。用户不愿提供更多资料也可仅做表格整理。
3. 数值整理读取 `skills/action-review/references/tool-contracts.md` 计算部分，使用 `skills/body-data-review/scripts/summarize_measurements.py`。比较窗口锚定最后一次记录日，不是默认今天；样本数和间隔必须随结果说明。不能执行时不假装运行，也不擅自补零、插值或把重复日平均。
4. 同条件可比性未知时只能说“这些记录的数值变化”。计算差值不等于体脂变化、有效减脂、增肌或疾病判断。家用体脂/肌肉等指标的含义与限制需匹配型号资料与独立证据，未取得材料就说明尚不能核对。
5. 用户要求根据变化调整行动时，先查看执行体验及相关条件，再转 action-review；一条记录不触发自动减吃或加练。

完成条件：数据来源可说明、歧义被标出、计算可复现，清楚区分数字结果与尚不能得出的健康结论。

示例：用户发“昨天 70，今天 71”，先核对单位、日期和条件；可以整理两条记录，但不能判断脂肪增加或推荐加练。
