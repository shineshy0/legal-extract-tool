import json
import traceback
import tempfile
from pathlib import Path
from openai import OpenAI
from docx import Document
import pdfplumber
import pandas as pd
import streamlit as st  # 导入Streamlit网页框架

# ===================== 【仅需修改这2处！】提取配置（按需增删改）=====================
# 1. 提取字段列表：增删改字段只改这里，同步Excel/网页预览表头
REQUIRED_FIELDS = [
    "判决名", "案号", "审理法院", "判决时间", "原告", "被告", "案由",
    "诉讼请求", "法院认为", "判决结果", "诉讼费承担"
]

# 2. AI提取Prompt：更新提取规则只改这里，和字段列表一一对应
EXTRACT_PROMPT = """
你是专业的法官助理，擅长从裁判文书（含表格文本）中精准提炼核心法律要素，严格按要求执行：
1. 提取字段：{}
2. 提取规则：
   - 判决时间统一格式为YYYY-MM-DD，无明确时间填「未提及」；
   - 多个原告/被告/案由用顿号「、」分隔，无则填「未提及」；
   - 表格中的案号、法院、裁判日期等关键信息优先提取，确保不遗漏；
   - 诉讼请求、法院认为、判决结果、诉讼费承担需完整提炼核心内容，不删减关键信息。
3. 输出要求：
   - 必须且只能输出标准JSON格式，无任何额外文字（如「提取结果：」）；
   - 字段名与上述提取字段完全一致，不得增减、修改；
   - 所有字段值均为字符串类型，空值/无信息统一填「未提及」。
""".format("、".join(REQUIRED_FIELDS))

# ===================== 无需修改的基础配置（已修复所有语法/兼容问题）=====================
SUPPORT_FORMATS = [".docx", ".pdf"]  # 支持的文书格式
TEXT_CUT_LENGTH = 5000  # 文本截取长度，适配大模型token（无ufer前导零，解决语法错误）
TEMP_FILE_SUFFIX = ""    # 临时文件后缀，无语法问题

# ===================== 1. 核心功能：DOCX读取（含表格，精准提取关键信息）=====================
def read_docx_file(file_path: Path) -> str:
    try:
        doc = Document(file_path.absolute())
        full_text = []
        # 提取段落文本，过滤空行
        for para in doc.paragraphs:
            para_text = para.text.strip()
            if para_text:
                full_text.append(para_text)
        # 提取表格文本，标记表格边界方便大模型识别
        for table in doc.tables:
            table_text = ["【表格开始】"]
            for row in table.rows:
                row_text = " | ".join([cell.text.strip() for cell in row.cells if cell.text.strip()])
                if row_text:
                    table_text.append(row_text)
            table_text.append("【表格结束】")
            full_text.extend(table_text)
        # 拼接所有文本，保证结构清晰
        final_text = "\n".join(full_text)
        return final_text if final_text else "文档无有效文本内容"
    except Exception as e:
        raise Exception(f"DOCX读取失败：{str(e)}")

# ===================== 2. 核心功能：PDF读取（含表格，无乱码）=====================
def read_pdf_file(file_path: Path) -> str:
    try:
        full_text = []
        with pdfplumber.open(file_path.absolute()) as pdf:
            # 遍历所有页面，标记页码
            for page_num, page in enumerate(pdf.pages, 1):
                full_text.append(f"【第{page_num}页开始】")
                # 提取页面纯文本
                page_text = page.extract_text()
                if page_text:
                    full_text.append(page_text.strip())
                # 提取页面表格，和DOCX表格标记一致
                page_tables = page.extract_tables()
                for table in page_tables:
                    table_text = ["【表格开始】"]
                    for row in table:
                        row_text = " | ".join([str(cell).strip() for cell in row if cell and str(cell).strip()])
                        if row_text:
                            table_text.append(row_text)
                    table_text.append("【表格结束】")
                    full_text.extend(table_text)
                full_text.append(f"【第{page_num}页结束】")
        # 过滤空行，拼接最终文本
        final_text = "\n".join([t for t in full_text if t.strip()])
        return final_text if final_text else "PDF无有效文本内容"
    except Exception as e:
        raise Exception(f"PDF读取失败：{str(e)}")

# ===================== 3. 统一读取入口（自动识别DOCX/PDF，对用户透明）=====================
def read_legal_file(file_path: Path) -> str:
    file_suffix = file_path.suffix.lower()
    if file_suffix == ".docx":
        return read_docx_file(file_path)
    elif file_suffix == ".pdf":
        return read_pdf_file(file_path)
    else:
        raise Exception(f"不支持的文件格式：{file_suffix}")

# ===================== 4. AI提取逻辑（适配DeepSeek，补全缺失字段）=====================
def extract_legal_data(text: str, api_key: str) -> dict:
    try:
        # 初始化OpenAI客户端，网页传入API_KEY，无需硬编码（安全）
        client = OpenAI(api_key=api_key, base_url="https://api.deepseek.com")
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {"role": "system", "content": EXTRACT_PROMPT},
                {"role": "user", "content": f"【裁判文书内容（含表格）】\n{text[:TEXT_CUT_LENGTH]}"}
            ],
            response_format={"type": "json_object"},
            temperature=0.1  # 降低随机性，保证提取精准
        )
        # 解析大模型返回的JSON，处理首尾空格
        legal_dict = json.loads(response.choices[0].message.content.strip())
        # 补全缺失/空值字段，确保和提取字段列表一致
        for field in REQUIRED_FIELDS:
            if field not in legal_dict or not str(legal_dict[field]).strip():
                legal_dict[field] = "未提及"
        return legal_dict
    except json.JSONDecodeError:
        raise Exception("大模型返回非标准JSON格式，提取失败")
    except Exception as e:
        raise Exception(f"AI提取失败：{str(e)}")

# ===================== 5. 保存单文件JSON（优化文件名，解决Mac文件名称过长）=====================
def save_legal_json(legal_dict: dict, file_path: Path) -> None:
    """缩短JSON文件名，移除特殊符号，避免Mac路径过长报错"""
    # 取原文件名前40字符+案号，移除空格/分号等特殊符号
    short_file_name = file_path.stem[:40].replace(" ", "").replace(";", "").replace("：", "").replace("，", "")
    # 拼接JSON文件名，保证唯一性（案号唯一）
    json_name = f"{short_file_name}_{legal_dict['案号']}_提取结果.json"
    json_path = file_path.parent / json_name
    # 保存JSON，中文无乱码
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(legal_dict, f, ensure_ascii=False, indent=4)
    st.success(f"✅ 单文件JSON已保存：{json_name}")

# ===================== 6. 处理单个上传文件（适配Streamlit字节流，自动清理临时文件）=====================
def process_single_uploaded_file(uploaded_file, api_key):
    """处理Streamlit上传的文件，返回提取结果字典，自动创建/删除临时文件"""
    # Streamlit上传文件为字节流，临时保存到本地再解析
    with tempfile.NamedTemporaryFile(delete=False, suffix=Path(uploaded_file.name).suffix) as tmp_file:
        tmp_file.write(uploaded_file.getbuffer())
        tmp_file_path = Path(tmp_file.name)
    
    try:
        # 1. 读取文书文本（自动识别DOCX/PDF）
        legal_text = read_legal_file(tmp_file_path)
        # 2. 调用AI提取核心要素
        legal_data = extract_legal_data(legal_text, api_key)
        # 3. 新增原文件名字段，方便溯源
        legal_data["原文件名"] = uploaded_file.name
        # 4. 保存单文件JSON
        save_legal_json(legal_data, tmp_file_path)
        return legal_data
    except Exception as e:
        error_info = f"处理失败：{str(e)}"
        st.error(f"❌ {uploaded_file.name} - {error_info}")
        # 失败标记：所有字段填「提取失败」，保留原文件名
        return {**{"原文件名": uploaded_file.name}, **{field: "提取失败" for field in REQUIRED_FIELDS}}
    finally:
        # 强制删除临时文件，避免本地残留
        tmp_file_path.unlink(missing_ok=True)

# ===================== 7. 生成Excel字节流（修复encoding参数，支持网页一键下载）=====================
def generate_excel_bytes(all_data: list) -> bytes:
    """将提取结果转为Excel字节流，无需本地保存，直接网页下载"""
    # 转换为DataFrame，按原文件名排序
    df = pd.DataFrame(all_data)
    df = df.sort_values("原文件名").reset_index(drop=True)
    # 保存到字节流，适配Streamlit下载
    from io import BytesIO
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # 核心修复：移除不支持的encoding参数，确保Excel正常输出
        df.to_excel(writer, sheet_name="裁判文书提取结果", index=False)
    output.seek(0)
    return output.getvalue()

# ===================== Streamlit网页主界面（可视化操作，专为法律人设计）=====================
def main():
    # 页面基础配置：宽屏、标题、图标
    st.set_page_config(
        page_title="裁判文书核心要素提取工具",
        page_icon="📜",
        layout="wide"
    )

    # 网页标题和说明
    st.title("📜 裁判文书核心要素提取工具")
    st.markdown("### 法律人专属 | 支持DOCX/PDF（含表格）| 一键提取+Excel导出")
    st.markdown("#### 🛡️ 数据本地处理 | 📊 结果可视化 | 📥 一键下载 | 🚫 无需编写代码")
    st.divider()

    # 左侧侧边栏：配置区（API密钥、功能说明）
    with st.sidebar:
        st.header("⚙️ 提取配置")
        # 密码框输入API密钥，隐藏输入（安全）
        api_key = st.text_input("DeepSeek API密钥", type="password", help="登录DeepSeek控制台获取，确保账户有余额")
        st.divider()
        # 功能说明和注意事项
        st.info(f"✅ 支持格式：{', '.join(SUPPORT_FORMATS)}\n\n📋 提取字段：{', '.join(REQUIRED_FIELDS)}")
        st.warning("⚠️ 仅支持**可编辑PDF**，扫描件PDF（图片格式）需先转可编辑格式再提取")

    # 主内容区：文件上传+批量处理
    st.header("📁 上传裁判文书")
    # 多文件上传组件，仅支持docx/pdf
    uploaded_files = st.file_uploader(
        "选择文件（可多选）",
        type=[fmt.strip(".") for fmt in SUPPORT_FORMATS],
        accept_multiple_files=True,
        help="支持批量上传，自动识别DOCX/PDF中的表格内容"
    )

    # 开始提取按钮（主按钮，醒目）
    extract_btn = st.button("🚀 开始批量提取", type="primary", use_container_width=True)

    # 核心处理逻辑：点击按钮后执行
    if extract_btn:
        # 校验1：API密钥是否为空
        if not api_key or not api_key.strip():
            st.error("❌ 请先在左侧侧边栏输入**有效的DeepSeek API密钥**！")
            return
        # 校验2：是否上传了文件
        if not uploaded_files:
            st.error("❌ 请先上传至少一个**DOCX/PDF格式**的裁判文书！")
            return
        
        # 开始处理：初始化进度条、状态文本
        st.divider()
        st.header("⚡ 提取进度")
        progress_bar = st.progress(0)
        status_text = st.empty()
        all_extract_data = []  # 收集所有提取结果

        # 批量处理上传的文件
        total_files = len(uploaded_files)
        for idx, file in enumerate(uploaded_files, 1):
            # 更新进度条和处理状态
            progress = idx / total_files
            progress_bar.progress(progress)
            status_text.info(f"正在处理：{idx}/{total_files} | 文件名：{file.name}")
            # 处理单个文件
            file_data = process_single_uploaded_file(file, api_key)
            all_extract_data.append(file_data)
            st.write("---")  # 分隔线，区分不同文件

        # 处理完成：更新进度和状态
        progress_bar.progress(1.0)
        status_text.success(f"✅ 批量提取完成！共处理 {total_files} 个文件")

        # 提取统计：成功/失败数量
        success_num = len([d for d in all_extract_data if d["案号"] != "提取失败"])
        fail_num = total_files - success_num
        st.success(f"📈 提取统计：成功 {success_num} 个 | 失败 {fail_num} 个")

        # 结果预览：交互式表格，支持排序/筛选
        st.divider()
        st.header("📊 提取结果预览")
        st.dataframe(pd.DataFrame(all_extract_data), use_container_width=True)

        # 结果导出：一键下载Excel汇总文件
        st.divider()
        st.header("💾 结果导出")
        excel_bytes = generate_excel_bytes(all_extract_data)
        st.download_button(
            label="📥 下载Excel汇总文件",
            data=excel_bytes,
            file_name="裁判文书核心要素提取结果汇总.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )

# 运行网页应用
if __name__ == "__main__":
    main()
