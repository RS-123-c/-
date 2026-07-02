# 深圳大学碳排放核算报告（{{ period_start }}~{{ period_end }}）

> 用途：作为 **碳排放 Word 报告** 的固定写作模板。大模型每次只能替换占位符中的数据与少量结论措辞，**不得改变章节结构与标题**。

## 一、统计时段与数据来源

- 统计时段：{{ period_start }} ~ {{ period_end }}
- 分钟数据条数：{{ n_rows }} 条
- 数据来源：Book1.xlsx 分钟级汇总
- 口径说明：用电分项为「电视 + 洗衣机 + 空调 + 其他」，均来自分钟级行数据汇总。

## 二、用电量与分项

- 总用电量：{{ total_kwh }} kWh  
  口径：该时段内各分钟行「电视+洗衣机+空调+其他」之和的累计（与四类分别求和再相加一致）。
- 分项电量（kWh）：
  - 电视：{{ television_kwh }}
  - 洗衣机：{{ laundry_kwh }}
  - 空调：{{ airconditioner_kwh }}
  - 其他：{{ others_kwh }}

## 三、碳排放核算

- 排放因子：{{ emission_factor }} kgCO2/kWh
- 碳排放总量：{{ carbon_emission_kg }} kgCO2（约 {{ carbon_emission_t }} 吨 CO2）
- 计算公式：碳排放量 = 用电量 × 排放因子

## 四、气温与空调负荷

- 时段平均气温：{{ mean_temp_c }} ℃
- 平均空调负荷比：{{ mean_ac_rate }}

## （可选）补充说明

{{ optional_notes }}
