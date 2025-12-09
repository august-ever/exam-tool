import streamlit as st
import pandas as pd
import random
import os
import re
import time
from docx import Document

# --- 0. 配置与初始化 ---
st.set_page_config(page_title="全能刷题王 V5", layout="centered")

DATA_DIR = "题库数据"
if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

# --- 1. 核心解析逻辑 (保持不变) ---
def parse_docx(file_path):
    doc = Document(file_path)
    questions = []
    current_type = None
    current_q = None
    
    type_pattern = re.compile(r'^[一二三四五六七八九十]+、\s*(判断|单选|选择|问答)')
    q_start_pattern = re.compile(r'^(\d+)[\.、]\s*(.*)')
    ans_pattern = re.compile(r'[（\(]\s*([A-Da-d√×xX])\s*[）\)]')
    opt_pattern = re.compile(r'\s*([A-D])[\.、]\s*')

    lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    
    for line in lines:
        type_match = type_pattern.search(line)
        if type_match:
            t_str = type_match.group(1)
            if '判断' in t_str: current_type = '判断题'
            elif '单选' in t_str or '选择' in t_str: current_type = '单选题'
            elif '问答' in t_str: current_type = '问答题'
            continue
        if not current_type: continue

        q_match = q_start_pattern.match(line)
        if q_match:
            if current_q: questions.append(current_q)
            content = q_match.group(2)
            current_q = {
                '题型': current_type, '题干': content, '答案': '',
                '选项A': '', '选项B': '', '选项C': '', '选项D': '', '试题解析': ''
            }
            a_match = ans_pattern.findall(content)
            if a_match:
                raw_ans = a_match[-1].upper()
                if raw_ans in ['√', 'V']: current_q['答案'] = '正确'
                elif raw_ans in ['×', 'X']: current_q['答案'] = '错误'
                else: current_q['答案'] = raw_ans
        elif current_q:
            if current_type == '单选题':
                line_with_split = opt_pattern.sub(r'||\1.', line)
                parts = line_with_split.split('||')
                for part in parts:
                    part = part.strip()
                    if not part: continue
                    if part.startswith('A.'): current_q['选项A'] = part[2:].strip()
                    elif part.startswith('B.'): current_q['选项B'] = part[2:].strip()
                    elif part.startswith('C.'): current_q['选项C'] = part[2:].strip()
                    elif part.startswith('D.'): current_q['选项D'] = part[2:].strip()
    if current_q: questions.append(current_q)
    return pd.DataFrame(questions)

def parse_csv_excel(file_path, filename):
    try:
        if filename.endswith('.csv'):
            try: df = pd.read_csv(file_path, encoding='utf-8')
            except: df = pd.read_csv(file_path, encoding='gbk')
        else: df = pd.read_excel(file_path)
        
        df.columns = [c.strip().replace('*', '') for c in df.columns]
        col_map = {'题目名称': '题干', '题目内容': '题干', '问题': '题干', '标准答案': '答案', '参考答案': '答案', '题目类型': '题型', '解析': '试题解析'}
        df = df.rename(columns=col_map)
        
        if '题干' not in df.columns: return pd.DataFrame()
        for c in ['题型', '题干', '答案', '试题解析', '选项A', '选项B', '选项C', '选项D']:
            if c not in df.columns: df[c] = None
        return df[['题型', '题干', '答案', '试题解析', '选项A', '选项B', '选项C', '选项D']]
    except: return pd.DataFrame()

def load_and_merge_data():
    all_files = os.listdir(DATA_DIR)
    df_list = []
    loaded_names = []
    for f in all_files:
        path = os.path.join(DATA_DIR, f)
        temp_df = pd.DataFrame()
        if f.endswith(('.csv', '.xls', '.xlsx')): temp_df = parse_csv_excel(path, f)
        elif f.endswith('.docx'): 
            try: temp_df = parse_docx(path)
            except: pass
        if not temp_df.empty:
            df_list.append(temp_df)
            loaded_names.append(f)
            
    if not df_list: return None, []
    full_df = pd.concat(df_list, axis=0, ignore_index=True)
    full_df['题型'] = full_df['题型'].astype(str).apply(lambda x: '单选题' if '单' in x or '选' in x else x)
    full_df['题型'] = full_df['题型'].apply(lambda x: '判断题' if '判' in x else x)
    full_df['题型'] = full_df['题型'].apply(lambda x: '问答题' if '问' in x else x)
    return full_df[full_df['题型'].isin(['单选题', '判断题', '问答题'])], loaded_names

# --- 2. Session State ---
if 'current_index' not in st.session_state: st.session_state.current_index = 0
if 'shuffled_indices' not in st.session_state: st.session_state.shuffled_indices = []
if 'show_answer' not in st.session_state: st.session_state.show_answer = False
# 增加一个 filter_hash 用于检测题型勾选变化时重置题目
if 'last_filter_config' not in st.session_state: st.session_state.last_filter_config = ""

# --- 3. 侧边栏设置 ---
st.sidebar.title("📚 题库 V5")
uploaded_files = st.sidebar.file_uploader("导入题库", type=['csv', 'xls', 'xlsx', 'docx'], accept_multiple_files=True)
if uploaded_files:
    for file in uploaded_files:
        with open(os.path.join(DATA_DIR, file.name), "wb") as f: f.write(file.getbuffer())
    st.rerun()

df, file_names = load_and_merge_data()

# 侧边栏显示文件列表
with st.sidebar.expander(f"已加载 {len(file_names)} 个文件"):
    for f in file_names: st.caption(f"📄 {f}")
    if st.button("清空题库", key="clean_btn"):
        for f in os.listdir(DATA_DIR): os.remove(os.path.join(DATA_DIR, f))
        st.rerun()

if df is not None and not df.empty:
    st.sidebar.markdown("---")
    st.sidebar.subheader("⚙️ 刷题设置")
    
    # ------------------ 修改处开始：恢复复选框 ------------------
    available_types = sorted(df['题型'].unique().tolist())
    selected_types = []
    
    st.sidebar.markdown("**请勾选要练习的题型：**")
    # 使用两列布局显示复选框，更紧凑
    cols = st.sidebar.columns(2)
    for i, t in enumerate(available_types):
        # 默认全部勾选
        if cols[i % 2].checkbox(t, value=True, key=f"type_{t}"):
            selected_types.append(t)
            
    if not selected_types:
        st.warning("⚠️ 请至少勾选一种题型！")
        st.stop()
    # ------------------ 修改处结束 ------------------
    
    filtered_df = df[df['题型'].isin(selected_types)].reset_index(drop=True)
    real_total = len(filtered_df) # 实际总题数
    
    # 模式选择
    mode = st.sidebar.radio("模式", ["顺序模式", "随机模式"])
    auto_next = st.sidebar.checkbox("✅ 答对自动下一题")

    # --- 随机抽题数量设定 ---
    exam_indices = [] 
    
    if mode == "随机模式":
        st.sidebar.markdown("### 🎲 随机设置")
        draw_count = st.sidebar.number_input(
            f"抽取题目数量 (共 {real_total} 题)", 
            min_value=1, 
            max_value=real_total, 
            value=min(50, real_total)
        )
        
        # 刷新按钮
        if st.sidebar.button("🔄 立即重新洗牌", type="primary"):
            st.session_state.shuffled_indices = random.sample(range(real_total), draw_count)
            st.session_state.current_index = 0
            st.session_state.show_answer = False
            st.rerun()
            
        # 逻辑：如果题型筛选变了(导致总数变了)，或者还没随机过，或者数量对不上 -> 重新随机
        if (not st.session_state.shuffled_indices) or (len(st.session_state.shuffled_indices) != draw_count):
             st.session_state.shuffled_indices = random.sample(range(real_total), draw_count)
             st.session_state.current_index = 0 # 重置进度
             
        exam_indices = st.session_state.shuffled_indices
        
    else:
        # 顺序模式
        exam_indices = list(range(real_total))
        st.session_state.shuffled_indices = []

    # 现在的总题数
    current_total_q = len(exam_indices)
    
    # 检测配置变化重置索引
    # 如果用户改了筛选复选框，real_total 会变，这里做一个安全重置
    current_config = f"{selected_types}_{mode}_{real_total}"
    if st.session_state.last_filter_config != current_config:
         st.session_state.current_index = 0
         st.session_state.last_filter_config = current_config
         st.rerun()

    if st.session_state.current_index >= current_total_q:
        st.session_state.current_index = 0

    # 获取真实索引
    real_idx = exam_indices[st.session_state.current_index]
    q_data = filtered_df.iloc[real_idx]

    # --- 4. 答题界面 ---
    st.progress((st.session_state.current_index + 1) / current_total_q)
    st.caption(f"当前模式：{mode} | 进度：{st.session_state.current_index + 1} / {current_total_q}")
    st.markdown(f"### {q_data['题干']}")

    user_choice = None
    is_correct = False
    # 增加 reshuffle_count 防止组件 key 重复报错
    q_key = f"q_{real_idx}_{mode}_{st.session_state.get('reshuffle_count', 0)}"

    if q_data['题型'] == '单选题':
        opts = [f"{tag}. {q_data[f'选项{tag}']}" for tag in ['A','B','C','D'] if pd.notna(q_data[f'选项{tag}'])]
        user_choice = st.radio("选项", opts, index=None, key=q_key)
        if user_choice and user_choice[0] == str(q_data['答案']).strip(): is_correct = True
    elif q_data['题型'] == '判断题':
        user_choice = st.radio("判断", ["正确", "错误"], index=None, key=q_key)
        if user_choice == str(q_data['答案']).strip(): is_correct = True
    elif q_data['题型'] == '问答题':
        st.info("请心中作答")
        with st.expander("草稿"): st.text_area("", key=f"note_{q_key}")

    # 自动下一题
    if auto_next and is_correct and not st.session_state.show_answer:
        st.toast("✅ 正确！")
        time.sleep(0.5)
        if st.session_state.current_index < current_total_q - 1:
            st.session_state.current_index += 1
            st.session_state.show_answer = False
            st.rerun()
        else:
            st.balloons()
            st.success("本轮测试结束！")

    # 按钮区
    st.markdown("---")
    c1, c2, c3 = st.columns(3)
    with c1:
        if st.button("🔍 解析"): st.session_state.show_answer = not st.session_state.show_answer
    with c2: 
        if st.button("⬅️ 上一题") and st.session_state.current_index > 0:
            st.session_state.current_index -= 1
            st.session_state.show_answer = False
            st.rerun()
    with c3:
        if st.session_state.current_index < current_total_q - 1:
            if st.button("下一题 ➡️", type="primary"):
                st.session_state.current_index += 1
                st.session_state.show_answer = False
                st.rerun()
        else:
            if st.button("🏁 结束"): st.balloons()

    if st.session_state.show_answer:
        st.success(f"正确答案：{q_data['答案']}")
        if pd.notna(q_data['试题解析']): st.info(f"解析：{q_data['试题解析']}")

else:
    st.info("👋 请先上传题库文件！")