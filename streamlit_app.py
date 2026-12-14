import io
import json
import streamlit as st
from openai import OpenAI
from pptx import Presentation

st.set_page_config(page_title="解題 PPT 生成器 Demo", page_icon="📊")
st.title("📊 題目 → 解題 PPT 生成器（GitHub Models 版）")

token = st.secrets.get("GITHUB_TOKEN", "")
if not token:
    st.warning("請先喺 Streamlit Secrets 設定 GITHUB_TOKEN。")
    st.stop()

question = st.text_area(
    "輸入一條題目",
    height=130,
    placeholder="例如：一件原價 $240 嘅外套做 8 折，折後價錢係幾多？",
)
model_name = st.text_input("GitHub 模型名稱", value="gpt-4o-mini")

if st.button("生成解題 PPT", type="primary"):
    if not question.strip():
        st.error("請先輸入題目。")
        st.stop()

    client = OpenAI(
        base_url="https://models.inference.ai.azure.com",
        api_key=token,
    )

    prompt = f"""
你係一位耐心嘅老師。請將以下學生題目拆解成 4 頁解題簡報內容。
唔好直接跳去最終答案，要引導學生思考。
請只輸出合法 JSON，格式如下：
{{
  "slides": [
    {{
      "title": "第 1 頁：題目重點與已知條件",
      "bullets": ["要點 1", "要點 2"]
    }}
  ]
}}
建議 4 頁分別係：1. 題目重點與已知條件、2. 解題思路與提示、3. 分步計算／推導、4. 易錯位與總結。
每頁 bullets 控制喺 2 至 4 點，每點盡量簡短（30 字內）。

題目：
{question}
"""

    with st.spinner("正在請 AI 拆解題目並生成 PPT..."):
        try:
            resp = client.chat.completions.create(
                model=model_name.strip(),
                messages=[{"role": "user", "content": prompt}],
                temperature=0.4,
            )
            raw_text = resp.choices[0].message.content or ""
            cleaned = raw_text.strip()
            if cleaned.startswith("```"):
                cleaned = cleaned.split("\n", 1)[-1]
                if cleaned.endswith("```"):
                    cleaned = cleaned.rsplit("```", 1)[0]
                cleaned = cleaned.strip()

            data = json.loads(cleaned)
            slides_data = data.get("slides", [])
            if not slides_data:
                st.error("AI 未能產生有效投影片資料，請再試一次。")
                st.stop()

            prs = Presentation()
            blank_layout = prs.slide_layouts[6]

            for s in slides_data:
                slide = prs.slides.add_slide(blank_layout)

                title_box = slide.shapes.add_textbox(
                    left=914400 * 0.7,
                    top=914400 * 0.5,
                    width=914400 * 8.6,
                    height=914400 * 0.9,
                )
                tf_title = title_box.text_frame
                tf_title.word_wrap = True
                tf_title.text = str(s.get("title", "解題步驟"))

                body_box = slide.shapes.add_textbox(
                    left=914400 * 0.7,
                    top=914400 * 1.6,
                    width=914400 * 8.6,
                    height=914400 * 5.0,
                )
                tf_body = body_box.text_frame
                tf_body.word_wrap = True

                bullets = s.get("bullets", [])
                for idx, b in enumerate(bullets):
                    p = tf_body.paragraphs[0] if idx == 0 else tf_body.add_paragraph()
                    p.text = f"• {b}"
                    p.space_after = 127000

            ppt_buffer = io.BytesIO()
            prs.save(ppt_buffer)
            ppt_buffer.seek(0)

            st.success("PPT 生成完成！")
            st.download_button(
                label="⬇️ 下載解題 PPT (.pptx)",
                data=ppt_buffer,
                file_name="solution_demo.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            )

            with st.expander("查看 AI 拆解內容（JSON）"):
                st.json(data)

        except Exception as e:
            st.error(f"生成失敗：{e}")
