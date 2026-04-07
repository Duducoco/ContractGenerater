# 合同 & 报价单生成器

一次性生成 **1 份合同 + 2 份报价单**（Word 格式）的桌面工具。

## 功能

- 从 `info.json` 读取供应商列表，下拉选择后自动填充公司名称和纳税人识别号
- 支持「数据标注」和「自定义」两种成本报价表格类型
- 合同单价、报价1单价、报价2单价分列输入，总价自动计算
- 金额实时显示小写（¥）和大写（人民币）
- 单价列自动将中文句号 `。` 转换为英文小数点 `.`
- 生成的 Word 文档包含供应商信息、业务描述、成本报价表、签署日期

## 环境要求

- Python 3.11+
- [uv](https://github.com/astral-sh/uv)

## 安装与运行

```bash
uv sync
uv run python main.py
```

## 配置文件 info.json

放在项目根目录，结构如下：

```json
{
  "invoice": {
    "title": "购买方名称",
    "taxpayer_id": "购买方纳税人识别号",
    "project_names": [
      {
        "label": "信息技术服务",
        "contract_title": "信息技术服务合同",
        "quote_title": "信息技术服务报价单"
      }
    ]
  },
  "companies": [
    {
      "provider": "供应商别名（显示在下拉列表）",
      "company_name": "公司全称",
      "tax_id": "纳税人识别号"
    }
  ]
}
```

`invoice` 字段用于预填购买方信息，其中 `project_names` 列表中每个条目对应「合同类型」下拉菜单的一个选项，`contract_title` 和 `quote_title` 分别作为生成的合同和报价单文档标题。`companies` 列表中每个条目对应供应商下拉菜单的一个选项；`provider` 为可选的简称，留空则直接显示 `company_name`。

## 项目结构

```
contract_app/
  ui.py       # Tkinter 界面
  docgen.py   # Word 文档生成
  rmb.py      # 人民币大写转换（基于 cn2an）
main.py       # 入口
info.json     # 供应商 & 购买方配置
```
