from typing import List, Dict, Any
from tenacity import retry, stop_after_attempt, wait_exponential

from openai import OpenAI
import google.generativeai as genai


GROUP_AND_WRITE_PROMPT = (
    "你将获得多篇文章的标题和正文。任务：\n"
    "1）先判断它们是否属于相同主题或可整合为若干主题组；\n"
    "2）对每个主题组生成一篇新的科普文章（若某篇与其他完全无关，则单独成文）；\n"
    "3）要求：\n"
    "- 语言通俗易懂，让小白读者也能理解原文全部信息；\n"
    "- 注意文章逻辑结构，分段合理，有必要的小标题；\n"
    "- 保留原文中的专业名词英文写法和少量有意义的英文；\n"
    "- 保留适量例子（可从原文提炼或整合）；\n"
    "- 不虚构信息，不加入与原文无关的内容。\n"
    "请用 Markdown 输出：每篇以一级或二级标题开始，后续使用小标题与段落组织。\n"
)


def _build_messages(items: List[Dict[str, str]]) -> List[Dict[str, str]]:
    user_content = ["以下是多篇文章："]
    for idx, it in enumerate(items, 1):
        user_content.append(f"\n---\n[第{idx}篇]\n标题：{it['title']}\n正文：\n{it['content']}")
    user_content.append("\n---\n请按上述要求输出。")
    content = "\n".join(user_content)
    return [
        {"role": "system", "content": GROUP_AND_WRITE_PROMPT},
        {"role": "user", "content": content},
    ]


@retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, max=10))
def _call_openai_compat(base_url: str, model: str, api_key: str, messages: List[Dict[str, str]]) -> str:
    client = OpenAI(api_key=api_key, base_url=base_url)
    resp = client.chat.completions.create(model=model, messages=messages, temperature=0.6)
    return resp.choices[0].message.content or ""


@retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, max=10))
def _call_gemini(api_key: str, messages: List[Dict[str, str]]) -> str:
    genai.configure(api_key=api_key)
    # Concatenate messages into single prompt
    prompt = []
    for m in messages:
        role = m.get("role")
        content = m.get("content", "")
        if role == "system":
            prompt.append(f"[系统]\n{content}")
        else:
            prompt.append(f"[用户]\n{content}")
    prompt_text = "\n\n".join(prompt)
    model = genai.GenerativeModel("gemini-1.5-pro")
    out = model.generate_content(prompt_text)
    return out.text or ""


def generate_integrated_markdown(items: List[Dict[str, str]], config: Dict[str, Any]) -> List[Dict[str, str]]:
    messages = _build_messages(items)
    provider = (config.get("provider") or "").strip()

    if provider in ("openai_compat", "custom_openai"):
        base_url = (config.get("openai_base_url") or "https://api.openai.com/v1").strip()
        model = (config.get("openai_model") or "gpt-4o-mini").strip()
        api_key = (config.get("openai_api_key") or "").strip()
        if not api_key:
            raise ValueError("缺少 OpenAI 兼容 API Key")
        md = _call_openai_compat(base_url, model, api_key, messages)
    elif provider == "gemini":
        api_key = (config.get("gemini_api_key") or "").strip()
        if not api_key:
            raise ValueError("缺少 Gemini API Key")
        md = _call_gemini(api_key, messages)
    else:
        # default: treat as openai compatible
        base_url = (config.get("openai_base_url") or "https://api.openai.com/v1").strip()
        model = (config.get("openai_model") or "gpt-4o-mini").strip()
        api_key = (config.get("openai_api_key") or "").strip()
        if not api_key:
            raise ValueError("缺少 OpenAI 兼容 API Key")
        md = _call_openai_compat(base_url, model, api_key, messages)

    # Split md into multiple articles if model returned multiple top-level headings
    articles: List[Dict[str, str]] = []
    current_title = None
    current_lines: List[str] = []

    def flush():
        nonlocal current_title, current_lines
        if current_title:
            articles.append({"title": current_title.strip('# ').strip(), "markdown": "\n".join(current_lines).strip()})
        current_title = None
        current_lines = []

    for line in (md or "").splitlines():
        if line.startswith("# ") or line.startswith("## "):
            # New article start if we already have a title
            if current_title is None:
                current_title = line.strip()
            else:
                flush()
                current_title = line.strip()
        else:
            current_lines.append(line)
    flush()

    if not articles:
        # Fallback single article
        articles = [{"title": items[0]["title"], "markdown": md or ""}]

    return articles