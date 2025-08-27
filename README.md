# 翻译质量检查工具

这是一个基于AI的中英文翻译质量检查工具，能够自动分析Word文档中的中英文对照翻译，提供专业的质量评估和改进建议。

## 项目结构

```
translation_check_tools/
└── bilingual_check/
    ├── bilingual_check.py  # 主程序文件
    ├── test.docx           # 测试文档示例
    └── translation_review.xlsx  # 生成的检查结果文件
```

## 功能特点

- **智能文本提取**：自动从Word文档的表格或段落中识别中英文对照文本
- **AI质量评估**：利用豆包API进行专业翻译质量检查，包括准确性、自然度和完整性
- **灵活的翻译原则**：支持并正确识别减译、增译和句子结构调整等翻译技巧
- **并发处理**：使用多线程并发处理多组翻译对，提高处理效率
- **详细结果报告**：将检查结果输出为Excel文件，包含错误列表和修改建议
- **简单一致性检查**：自动检查数字、专有名词等简单一致性问题
- **错误处理机制**：包含API调用重试机制，提高工具稳定性

## 安装要求

- Python 3.7+ 
- 依赖包：
  - python-docx (处理Word文档)
  - pandas (数据处理)
  - openpyxl (Excel文件生成)
  - tqdm (进度显示)
  - regex (高级正则表达式)
  - requests (HTTP请求)

## 环境变量设置

工具需要设置以下环境变量来访问豆包API：

### Windows PowerShell
```powershell
# 持久设置（重启后依然生效）
setx ARK_API_KEY "your_api_key"

# 或仅在当前会话生效
$env:ARK_API_KEY="your_api_key"
$env:DOBAO_MODEL="your_model_id"  # 例如: doubao-pro-32k
```

### Linux/macOS
```bash
export ARK_API_KEY="your_api_key"
export DOBAO_MODEL="your_model_id"  # 例如: doubao-pro-32k
```

> 注意：如果未设置DOBAO_MODEL，工具会默认使用doubao-pro-32k模型。

## 使用方法

1. 确保已安装所有依赖包
   ```
   pip install python-docx pandas openpyxl tqdm regex requests
   ```

2. 在命令行中执行以下命令：
   ```
   python bilingual_check.py your_document.docx
   ```

3. 工具会自动分析文档并生成结果文件：`translation_review.xlsx`

## 翻译质量评估标准

工具使用以下标准评估翻译质量：

- **Meaning Preservation (意义保留)**：英文翻译是否准确传达了中文原文的核心含义
- **Naturalness (自然度)**：翻译是否符合英文表达习惯，流畅易读
- **Context Adaptation (语境适应)**：认可以下翻译技巧是合理的：
  - **Omission (减译)**：省略不影响核心意思的冗余或文化特定元素
  - **Addition (增译)**：添加必要的澄清元素使翻译更自然
  - **Sentence Structure Adjustment (句子结构调整)**：调整句子结构以符合英文语法

## 输出结果说明

生成的Excel文件包含以下字段：

| 字段名 | 说明 |
|-------|------|
| index | 翻译对的索引 |
| chinese | 中文原文 |
| english | 英文翻译 |
| accuracy | 准确性评估 (OK/Problem及原因) |
| naturalness | 自然度评估 (OK/Problem及原因) |
| completeness | 完整性评估 (OK/Problem及原因) |
| translation_type | 翻译类型分类 |
| errors | 检测到的具体问题列表 |
| suggested_revision | 建议的改进翻译 |
| numbers_cn | 中文原文中的数字 |
| numbers_en | 英文翻译中的数字 |
| numbers_match | 数字是否一致 |
| caps_en | 英文中的全大写词（可能是专有名词） |
| english_in_cn | 中文原文中的英文词 |

## 注意事项

1. 工具会优先从Word文档的表格中提取中英文对照文本
2. 如果文档中没有表格，则会尝试按段落交替识别中英文
3. 工具具有重试机制，当API调用失败时会自动重试最多3次
4. 建议根据API的速率限制调整并发数（默认为6）
5. 工具不会将合理的减译、增译和句子结构调整视为错误

## 故障排除

- **API连接问题**：确保ARK_API_KEY环境变量设置正确，并且网络连接正常
- **文档解析问题**：确保Word文档格式规范，中英文对照清晰
- **Excel结果问题**：确保已安装openpyxl包，用于生成Excel文件

如有其他问题，请检查控制台输出的错误信息，或尝试调整环境变量设置。