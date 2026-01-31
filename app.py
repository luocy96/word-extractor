import streamlit as st
import pandas as pd
from docx import Document
from docx.enum.text import WD_COLOR_INDEX
import io
import os

# --- Helper Functions ---

def get_cell_highlight_status(cell):
    """Check if a cell contains yellow highlighted text."""
    try:
        for p in cell.paragraphs:
            for run in p.runs:
                if run.font.highlight_color == WD_COLOR_INDEX.YELLOW:
                    return True
    except Exception:
        pass
    return False

def get_next_cell_index(row, current_index):
    """Find the index of the next cell that is not a merged repeat of the current one."""
    current_element = row.cells[current_index]._element
    next_index = current_index + 1
    while next_index < len(row.cells) and row.cells[next_index]._element is current_element:
        next_index += 1
    return next_index

def extract_from_doc_by_highlight(doc):
    """
    Extract data based on highlights in the document.
    Returns:
        data: dict of {key: value}
        schema: dict of {(t_idx, r_idx, c_idx): key_text}
    """
    data = {}
    schema = {}
    
    for t_idx, table in enumerate(doc.tables):
        for r_idx, row in enumerate(table.rows):
            processed_indices = set()
            i = 0
            while i < len(row.cells):
                if i in processed_indices:
                    i += 1
                    continue
                
                # Check merge repeat for current cell
                if i > 0 and row.cells[i]._element is row.cells[i-1]._element:
                    processed_indices.add(i)
                    i += 1
                    continue
                    
                cell = row.cells[i]
                if get_cell_highlight_status(cell):
                    key = cell.text.strip()
                    
                    # Record in schema
                    schema[(t_idx, r_idx, i)] = key
                    
                    processed_indices.add(i)
                    
                    # Find value cell
                    val_idx = get_next_cell_index(row, i)
                    
                    if val_idx < len(row.cells):
                        val_cell = row.cells[val_idx]
                        
                        # If value cell is also highlighted, it's a key, so current value is empty
                        if get_cell_highlight_status(val_cell):
                            data[key] = ""
                        else:
                            data[key] = val_cell.text.strip()
                            # Mark val_cell (and its repeats) as processed
                            val_element = val_cell._element
                            curr = val_idx
                            while curr < len(row.cells) and row.cells[curr]._element is val_element:
                                processed_indices.add(curr)
                                curr += 1
                    else:
                        data[key] = ""
                
                i += 1
                
    return data, schema

def extract_from_doc_by_schema(doc, schema):
    """
    Extract data based on a provided location schema.
    """
    data = {}
    for (t_idx, r_idx, c_idx), key in schema.items():
        try:
            if t_idx < len(doc.tables):
                table = doc.tables[t_idx]
                if r_idx < len(table.rows):
                    row = table.rows[r_idx]
                    if c_idx < len(row.cells):
                        # Find value
                        val_idx = get_next_cell_index(row, c_idx)
                        if val_idx < len(row.cells):
                            if (t_idx, r_idx, val_idx) in schema:
                                data[key] = ""
                            else:
                                data[key] = row.cells[val_idx].text.strip()
                        else:
                            data[key] = ""
        except Exception:
            pass
    return data

# --- Main App ---

st.set_page_config(page_title="Word表格数据智能提取助手", layout="wide")

st.title("📄 Word表格数据智能提取与合并助手")
st.markdown("""
本工具支持从多个Word文档中提取数据并合并为Excel。
**提取规则**：
1. 自动识别文档中**标黄**的文字作为表头字段。
2. 提取标黄字段后的内容作为数据值。
3. 若某文档未标黄，将自动使用其他文档的提取模板进行智能匹配。
""")

uploaded_files = st.file_uploader("请上传Word文件 (.docx)", type=["docx"], accept_multiple_files=True)

if uploaded_files:
    if st.button("开始提取与合并"):
        with st.spinner('正在处理中...'):
            all_data = []
            global_schema = {}
            pending_files = [] # Files that didn't have highlights
            
            # Temporary save for docx processing (python-docx needs file-like object or path)
            # python-docx can open file-like objects directly
            
            progress_bar = st.progress(0)
            
            # Pass 1: Extract from files with highlights and build schema
            for idx, uploaded_file in enumerate(uploaded_files):
                try:
                    doc = Document(uploaded_file)
                    data, schema = extract_from_doc_by_highlight(doc)
                    
                    if schema:
                        data['来源文件'] = uploaded_file.name
                        all_data.append(data)
                        global_schema.update(schema)
                    else:
                        uploaded_file.seek(0) # Reset pointer
                        pending_files.append((uploaded_file.name, Document(uploaded_file)))
                except Exception as e:
                    st.error(f"读取文件 {uploaded_file.name} 失败: {e}")
                
                progress_bar.progress((idx + 1) / len(uploaded_files) * 0.5)

            # Pass 2: Process pending files
            if global_schema and pending_files:
                for idx, (fname, doc) in enumerate(pending_files):
                    try:
                        data = extract_from_doc_by_schema(doc, global_schema)
                        if data:
                            data['来源文件'] = fname
                            all_data.append(data)
                    except Exception as e:
                        st.error(f"处理文件 {fname} 失败: {e}")
                    
                    progress_bar.progress(0.5 + (idx + 1) / len(pending_files) * 0.5)
            elif pending_files:
                st.warning(f"{len(pending_files)} 个文件未检测到标黄字段，且无法从其他文件中学习模板。")

            progress_bar.progress(1.0)

            if all_data:
                df = pd.DataFrame(all_data)
                
                # Organize columns
                cols = list(df.columns)
                if '来源文件' in cols:
                    cols.remove('来源文件')
                    cols.insert(0, '来源文件')
                    df = df[cols]
                
                st.success(f"成功提取 {len(df)} 条数据！")
                st.dataframe(df)
                
                # Excel Download
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    df.to_excel(writer, index=False)
                
                st.download_button(
                    label="📥 下载 Excel 文件",
                    data=buffer.getvalue(),
                    file_name="merged_yellow_fields.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                st.error("未能从上传的文件中提取到任何数据。请确保至少有一个文件中包含标黄的表头字段。")

else:
    st.info("请先上传文件。")
