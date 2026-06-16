# mx-data Skill

## 妙想金融数据 (MXSKILLS)


基于东方财富权威数据库的金融数据查询工具，支持行情、财务及关联关系数据。

### 环境变量

- `MX_APIKEY`: 通过东方财富妙想 Skills 页面获取的 API Key

### 使用方法

```bash
python mx_data.py "查询问句" [输出目录]
```

### 功能特点

- 支持财务数据、公司信息、股东数据、高管数据等
- 自然语言查询，自动转换为 API 查询
- 输出 Excel 多 Sheet + 描述文件 + 原始 JSON

### 与 akshare 的协作

当查询涉及"实时行情"时，mx-data 会自动调用 akshare 获取实时行情并合并到 Excel 输出中：

**触发关键词**：实时行情、实时、现价、最新价、今日涨跌、股价、涨停跌停等

**排除关键词**：历史、K线、财务、营收、年报等（这些查询走 MX API）

### 输出说明

- `mx_data_{query}.xlsx`: 多 Sheet Excel 文件
- `mx_data_{query}_description.txt`: 数据描述文件
- `mx_data_{query}_raw.json`: API 原始响应 JSON
