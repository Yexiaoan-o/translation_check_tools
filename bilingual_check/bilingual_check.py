"""
使用说明:

在Windows PowerShell中设置环境变量:
  setx ARK_API_KEY "your_api_key"  # 持久设置
  $env:ARK_API_KEY="your_api_key"  # 当前会话生效
  $env:DOBAO_MODEL="your_model_id"  # 例如: doubao-pro-32k

在Linux/macOS中设置环境变量:
  export ARK_API_KEY="your_api_key"
  export DOBAO_MODEL="your_model_id"  # 例如: doubao-pro-32k

运行工具:
  python bilingual_check.py test.docx

输出:
  translation_review.xlsx
"""

import os
import sys
import re
import json
import time
import requests
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Tuple, Optional
from docx import Document
import pandas as pd
from tqdm import tqdm
import regex as reg

# ---------- config ----------
# 获取豆包API配置（使用curl示例中的ARK_API_KEY命名）
ark_api_key = os.getenv("ARK_API_KEY")
dobao_model = os.getenv("DOBAO_MODEL")

if not ark_api_key:
    raise RuntimeError("Please set ARK_API_KEY environment variable.")
if not dobao_model:
    dobao_model = "doubao-pro-32k"  # 默认使用doubao-pro-32k模型
    print(f"Using default model: {dobao_model}")

API_URL = "https://ark.cn-beijing.volces.com/api/v3/chat/completions" # 替换成实际的API URL
MAX_WORKERS = 6          # 并发数，按需调（注意API速率限制）

# ---------- helpers ----------
def extract_pairs_from_docx(path: str) -> List[Tuple[str,str]]:
    doc = Document(path)
    pairs = []

    # 1) 如果文档包含表格且第一表格为双列（常见对照格式），优先使用表格
    if doc.tables:
        for table in doc.tables:
            # 仅处理列数>=2的表格
            if len(table.columns) >= 2:
                for row in table.rows:
                    left = row.cells[0].text.strip()
                    right = row.cells[1].text.strip()
                    if left or right:
                        pairs.append((left, right))
        if pairs:
            return pairs

    # 2) 否则按段落交替：中文段 -> 英文段
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip() != ""]
    i = 0
    while i < len(paras)-1:
        a = paras[i]
        b = paras[i+1]
        # heuristic: if a contains CJK characters it's probably Chinese
        if re.search(r'[\u4e00-\u9fff]', a) and not re.search(r'[\u4e00-\u9fff]', b):
            pairs.append((a, b))
            i += 2
        else:
            # fallback: treat paragraphs as alternating anyway
            pairs.append((a, b))
            i += 2
    # if odd leftover, append with empty translation
    if i == len(paras)-1:
        pairs.append((paras[-1], ""))
    return pairs

def simple_consistency_checks(cn: str, en: str) -> dict:
    """检查数字、英文大写单词（可能是专有名词）是否一致。"""
    out = {}
    nums_cn = re.findall(r'\d+[\d,\.]*', cn)
    nums_en = re.findall(r'\d+[\d,\.]*', en)
    out['numbers_cn'] = nums_cn
    out['numbers_en'] = nums_en
    out['numbers_match'] = (nums_cn == nums_en)

    # 简单抽取全大写词（可能为缩写/专有名）
    caps_en = re.findall(r'\b[A-Z]{2,}\b', en)
    out['caps_en'] = caps_en

    # 中英文中可能出现的关键英文词（如产品名直接出现在中文中）
    english_in_cn = re.findall(r'[A-Za-z0-9\-\.\_]{2,}', cn)
    out['english_in_cn'] = english_in_cn
    return out

def build_prompt(cn: str, en: str) -> str:
    # 要求输出 JSON，方便解析
    prompt = f"""
You are an expert bilingual (Chinese-English) translation QA assistant with deep understanding of translation principles.
Compare the Chinese source and the English translation carefully, considering the following translation principles:

1. **Meaning Preservation**: The primary goal is to ensure the English translation accurately conveys the meaning of the Chinese source.
2. **Naturalness**: The translation should read fluently in English without awkward phrasing.
3. **Context Adaptation**: Recognize that effective translation often requires:
   - **Omission (减译)**: Omission of redundant or culture-specific elements that don't affect core meaning
   - **Addition (增译)**: Addition of clarifying elements to make the translation more natural in English
   - **Sentence Structure Adjustment**: Restructuring sentences to follow English syntax patterns
   - These are NOT errors if they enhance communication of the original meaning.

Return a JSON object EXACTLY (no extra text) with these fields:
- accuracy: "OK" or "Problem" (brief reason if Problem) - focus on whether core meaning is preserved
- naturalness: "OK" or "Problem" (brief reason if Problem) - focus on English fluency and readability
- completeness: "OK" or "Problem" (brief reason if Problem) - consider if key information is missing
- errors: a list of up to 6 short items describing concrete issues (mistranslation of key terms, critical omissions that change meaning, factual errors, unnatural phrasing that hinders understanding, inconsistent terminology, etc.)
- suggested_revision: provide a short improved English sentence/paragraph (or empty string if not needed)
- translation_type: categorize the translation approach (e.g., "Literal Translation", "Free Translation", "Adapted Translation", "Combined Approach")

Chinese: '{cn}'
English: '{en}'

Important:
- Do NOT consider appropriate omission, addition, or sentence structure adjustment as errors.
- Focus on whether the English translation effectively communicates the intended meaning of the Chinese source.
- Output must be a single valid JSON object;
- Output nothing else.
- Keep fields concise. errors should be an array of strings.
"""
    return prompt

def call_doubao_check(prompt: str) -> Optional[dict]:
    max_retries = 3
    retry_delay = 2  # 秒
    
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {ark_api_key}"
    }
    
    for attempt in range(max_retries):
        try:
            # 构建请求体，按照curl示例中的格式
            payload = {
                "model": dobao_model,
                "messages": [
                    {
                        "content": [
                            {
                                "text": prompt,
                                "type": "text"
                            }
                        ],
                        "role": "user"
                    }
                ],
                "temperature": 0.0,
                "max_tokens": 800
            }
            
            # 发送HTTP请求
            response = requests.post(
                API_URL,
                headers=headers,
                json=payload,
                timeout=60  # 超时设置为60秒
            )
            
            # 检查响应状态
            if response.status_code != 200:
                raise Exception(f"API returned status code {response.status_code}: {response.text}")
            
            # 解析响应
            resp_json = response.json()
            if "choices" not in resp_json or not resp_json["choices"]:
                raise Exception("No choices in API response")
            
            message = resp_json["choices"][0].get("message", {})
            text = message.get("content", "").strip()
            
            # extract first JSON-like substring
            m = reg.search(r'(\{(?:.|\n)*\})', text)
            json_text = m.group(1) if m else text
            # sometimes model returns trailing commas or single quotes - try to fix common issues
            json_text = json_text.replace("\n", " ")
            # use a permissive fix: replace single quotes with double quotes if needed
            if json_text.count('"') < json_text.count("'"):
                json_text = json_text.replace("'", '"')
            # remove trailing commas before } or ]
            json_text = re.sub(r',\s*([\}\]])', r'\\1', json_text)
            data = json.loads(json_text)
            return data
        except Exception as e:
            if attempt < max_retries - 1:
                print(f"Doubao error (attempt {attempt+1}/{max_retries}): {e}, retrying in {retry_delay}s...")
                time.sleep(retry_delay)
            else:
                print(f"Doubao error (attempt {attempt+1}/{max_retries}): {e}")
                return None

# ---------- main flow ----------
def process_pairs(pairs: List[Tuple[str,str]]):
    results = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        futures = {}
        for idx, (cn, en) in enumerate(pairs):
            prompt = build_prompt(cn, en)
            futures[ex.submit(call_doubao_check, prompt)] = (idx, cn, en)

        for fut in tqdm(as_completed(futures), total=len(futures), desc="Checking"):
            idx, cn, en = futures[fut]
            data = fut.result()
            checks = simple_consistency_checks(cn, en)
            if data is None:
                # fallback: mark as error
                row = {
                    "index": idx,
                    "chinese": cn,
                    "english": en,
                    "accuracy": "Error",
                    "naturalness": "Error",
                    "completeness": "Error",
                    "errors": ["AI check failed or parse error"],
                    "suggested_revision": "",
                    **checks
                }
            else:
                row = {
                    "index": idx,
                    "chinese": cn,
                    "english": en,
                    "suggested_revision": data.get("suggested_revision", ""),
                    "accuracy": data.get("accuracy", ""),
                    "naturalness": data.get("naturalness", ""),
                    "completeness": data.get("completeness", ""),
                    "translation_type": data.get("translation_type", "Not specified"),
                    "errors": "; ".join(data.get("errors", [])),
                    **checks
                }
            results.append(row)
    # sort by index
    results = sorted(results, key=lambda x: x["index"])
    return results

def save_results(results: List[dict], out_path="translation_review.xlsx"):
    df = pd.DataFrame(results)
    # Expand long text nicely
    pd.set_option("display.max_colwidth", 1000)
    df.to_excel(out_path, index=False)
    print("Saved:", out_path)

# ---------- CLI ----------
def main():
    if len(sys.argv) < 2:
        print("Usage: python check_doubao.py input.docx")
        sys.exit(1)
    inp = sys.argv[1]
    pairs = extract_pairs_from_docx(inp)
    print(f"Found {len(pairs)} pairs.")
    results = process_pairs(pairs)
    save_results(results)

if __name__ == "__main__":
    main()