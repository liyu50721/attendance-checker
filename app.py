import streamlit as st
import pandas as pd
import re
from collections import Counter
from io import BytesIO

# 设定网页标题和图标
st.set_page_config(page_title="考勤核对神器", page_icon="📋", layout="centered")

st.title("📋 活动考勤自动核对系统")
st.write("请将当天的【预计名单】和【实际签到】CSV 或 Excel 文件拖拽至下方，一键生成差异报告！")
st.info("⚠️ 注意：两个文件都必须包含 `Membership ID` 栏位！")

# 创建左右两个上传区域
col1, col2 = st.columns(2)
with col1:
    st.subheader("1. 预计出席 (predict)")
    predict_file = st.file_uploader("上传 predict 名单", type=['csv', 'xlsx', 'xls'], key="predict")
with col2:
    st.subheader("2. 实际签到 (actual)")
    actual_file = st.file_uploader("上传 actual 名单", type=['csv', 'xlsx', 'xls'], key="actual")

# 生成报告按钮
if st.button("🚀 开始生成核对报告", type="primary", use_container_width=True):
    if predict_file is None or actual_file is None:
        st.error("⚠️ 请确保两个文件都已上传！")
    else:
        with st.spinner("正在高速核对数据中..."):
            expected_ids = []
            actual_ids = []
            id_to_name = {}

            # ==============================
            # --- 1. 读取预计名单 (Predict) ---
            # ==============================
            try:
                if predict_file.name.lower().endswith('.csv'):
                    df_predict = pd.read_csv(predict_file)
                else:
                    df_predict = pd.read_excel(predict_file)
                    
                # 清理表头空格
                df_predict.columns = df_predict.columns.astype(str).str.strip()
                
                if 'Membership ID' not in df_predict.columns:
                    st.error("❌ 预计名单(Predict)中找不到 'Membership ID' 栏位，请检查表头！")
                    st.stop()
                    
                df_predict = df_predict.dropna(subset=['Membership ID'])
                
                for _, row in df_predict.iterrows():
                    mem_id = str(row['Membership ID']).strip()
                    # 如果有Name列则记录
                    name = str(row['Name']).strip() if 'Name' in df_predict.columns else "未知"
                    expected_ids.append(mem_id)
                    id_to_name[mem_id] = name
                    
            except Exception as e:
                st.error(f"读取预计名单失败: {e}")
                st.stop()

            # ==============================
            # --- 2. 读取实际名单 (Actual) ---
            # ==============================
            try:
                if actual_file.name.lower().endswith('.csv'):
                    df_actual = pd.read_csv(actual_file)
                else:
                    df_actual = pd.read_excel(actual_file)
                    
                # 清理表头空格
                df_actual.columns = df_actual.columns.astype(str).str.strip()
                
                if 'Membership ID' not in df_actual.columns:
                    st.error("❌ 实际名单(Actual)中找不到 'Membership ID' 栏位，请检查表头！")
                    st.stop()
                    
                df_actual = df_actual.dropna(subset=['Membership ID'])
                
                for _, row in df_actual.iterrows():
                    mem_id = str(row['Membership ID']).strip()
                    actual_ids.append(mem_id)
                    
                    # 如果实际签到表也有 Name 栏位，顺便抓取名字并清理等级（防止空降人员没名字）
                    if 'Name' in df_actual.columns and mem_id not in id_to_name:
                        raw_name = str(row['Name']).strip()
                        clean_name = re.sub(r'.*(青铜|银卡|金卡|钻石卡|Bronze|Silver|Gold|Diamond)\s*', '', raw_name).strip()
                        id_to_name[mem_id] = clean_name
                        
            except Exception as e:
                st.error(f"读取实际名单失败: {e}")
                st.stop()

            # ==============================
            # --- 3. 核心核对逻辑 ---
            # ==============================
            expected_counts = Counter(expected_ids)
            actual_counts = Counter(actual_ids)

            absent_list = []
            walkin_list = []
            all_unique_ids = set(expected_counts.keys()).union(set(actual_counts.keys()))

            for mem_id in all_unique_ids:
                exp_count = expected_counts.get(mem_id, 0)
                act_count = actual_counts.get(mem_id, 0)
                
                # 报名未到 (缺席)
                if exp_count > act_count:
                    for _ in range(exp_count - act_count):
                        absent_list.append({'Membership ID': mem_id, 'Name': id_to_name.get(mem_id, '未知'), 'Status': '报名未到 (缺席)'})
                
                # 未报名签到 (空降)
                elif act_count > exp_count:
                    for _ in range(act_count - exp_count):
                        walkin_list.append({'Membership ID': mem_id, 'Name': id_to_name.get(mem_id, '未知'), 'Status': '未报名签到 (空降)'})

            df_absent = pd.DataFrame(absent_list)
            df_walkin = pd.DataFrame(walkin_list)

            # ==============================
            # --- 4. 生成 Excel 报告 ---
            # ==============================
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                if not df_absent.empty:
                    df_absent.to_excel(writer, sheet_name='该来没来(缺席)', index=False)
                else:
                    pd.DataFrame({'状态': ['全员出席！']}).to_excel(writer, sheet_name='该来没来(缺席)', index=False)

                if not df_walkin.empty:
                    df_walkin.to_excel(writer, sheet_name='来了没报名(空降)', index=False)
                else:
                    pd.DataFrame({'状态': ['无空降人员！']}).to_excel(writer, sheet_name='来了没报名(空降)', index=False)

            excel_data = output.getvalue()

            # ==============================
            # --- 5. 网页反馈结果与数据展示 ---
            # ==============================
            st.success("✅ 核对完成！")
            st.info(f"📊 **预计出席总人次:** {len(expected_ids)} 人次 ｜ **实际签到总人次:** {len(actual_ids)} 人次")
            
            st.divider() 

            # --- 直接在网页上显示【缺席名单】 ---
            st.subheader("🚨 该来没来 (缺席) 名单")
            if not df_absent.empty:
                # 使用 st.dataframe 展示表格，并让它自适应宽度
                st.dataframe(df_absent, use_container_width=True)
            else:
                st.success("🎉 太棒了！所有报名的人都到齐了！")

            # --- 用折叠面板显示【空降名单】 ---
            with st.expander("👀 点击查看：未报名签到 (空降) 名单"):
                if not df_walkin.empty:
                    st.dataframe(df_walkin, use_container_width=True)
                else:
                    st.info("✅ 没有任何空降人员。")

            st.divider()

            # 显示下载按钮
            st.download_button(
                label="📥 点击下载【完整考勤差异报告 Excel】",
                data=excel_data,
                file_name="考勤差异报告_Output.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )import streamlit as st
import pandas as pd
import re
from collections import Counter
from io import BytesIO

# 设定网页标题和图标
st.set_page_config(page_title="考勤核对神器", page_icon="📋", layout="centered")

st.title("📋 活动考勤自动核对系统")
st.write("请将当天的【预计名单】和【实际签到】CSV 或 Excel 文件拖拽至下方，一键生成差异报告！")
st.info("⚠️ 注意：两个文件都必须包含 `Membership ID` 栏位！")

# 创建左右两个上传区域
col1, col2 = st.columns(2)
with col1:
    st.subheader("1. 预计出席 (predict)")
    predict_file = st.file_uploader("上传 predict 名单", type=['csv', 'xlsx', 'xls'], key="predict")
with col2:
    st.subheader("2. 实际签到 (actual)")
    actual_file = st.file_uploader("上传 actual 名单", type=['csv', 'xlsx', 'xls'], key="actual")

# 生成报告按钮
if st.button("🚀 开始生成核对报告", type="primary", use_container_width=True):
    if predict_file is None or actual_file is None:
        st.error("⚠️ 请确保两个文件都已上传！")
    else:
        with st.spinner("正在高速核对数据中..."):
            expected_ids = []
            actual_ids = []
            id_to_name = {}

            # ==============================
            # --- 1. 读取预计名单 (Predict) ---
            # ==============================
            try:
                if predict_file.name.lower().endswith('.csv'):
                    df_predict = pd.read_csv(predict_file)
                else:
                    df_predict = pd.read_excel(predict_file)
                    
                # 清理表头空格
                df_predict.columns = df_predict.columns.astype(str).str.strip()
                
                if 'Membership ID' not in df_predict.columns:
                    st.error("❌ 预计名单(Predict)中找不到 'Membership ID' 栏位，请检查表头！")
                    st.stop()
                    
                df_predict = df_predict.dropna(subset=['Membership ID'])
                
                for _, row in df_predict.iterrows():
                    mem_id = str(row['Membership ID']).strip()
                    # 如果有Name列则记录
                    name = str(row['Name']).strip() if 'Name' in df_predict.columns else "未知"
                    expected_ids.append(mem_id)
                    id_to_name[mem_id] = name
                    
            except Exception as e:
                st.error(f"读取预计名单失败: {e}")
                st.stop()

            # ==============================
            # --- 2. 读取实际名单 (Actual) ---
            # ==============================
            try:
                if actual_file.name.lower().endswith('.csv'):
                    df_actual = pd.read_csv(actual_file)
                else:
                    df_actual = pd.read_excel(actual_file)
                    
                # 清理表头空格
                df_actual.columns = df_actual.columns.astype(str).str.strip()
                
                if 'Membership ID' not in df_actual.columns:
                    st.error("❌ 实际名单(Actual)中找不到 'Membership ID' 栏位，请检查表头！")
                    st.stop()
                    
                df_actual = df_actual.dropna(subset=['Membership ID'])
                
                for _, row in df_actual.iterrows():
                    mem_id = str(row['Membership ID']).strip()
                    actual_ids.append(mem_id)
                    
                    # 如果实际签到表也有 Name 栏位，顺便抓取名字并清理等级（防止空降人员没名字）
                    if 'Name' in df_actual.columns and mem_id not in id_to_name:
                        raw_name = str(row['Name']).strip()
                        clean_name = re.sub(r'.*(青铜|银卡|金卡|钻石卡|Bronze|Silver|Gold|Diamond)\s*', '', raw_name).strip()
                        id_to_name[mem_id] = clean_name
                        
            except Exception as e:
                st.error(f"读取实际名单失败: {e}")
                st.stop()

            # ==============================
            # --- 3. 核心核对逻辑 ---
            # ==============================
            expected_counts = Counter(expected_ids)
            actual_counts = Counter(actual_ids)

            absent_list = []
            walkin_list = []
            all_unique_ids = set(expected_counts.keys()).union(set(actual_counts.keys()))

            for mem_id in all_unique_ids:
                exp_count = expected_counts.get(mem_id, 0)
                act_count = actual_counts.get(mem_id, 0)
                
                # 报名未到 (缺席)
                if exp_count > act_count:
                    for _ in range(exp_count - act_count):
                        absent_list.append({'Membership ID': mem_id, 'Name': id_to_name.get(mem_id, '未知'), 'Status': '报名未到 (缺席)'})
                
                # 未报名签到 (空降)
                elif act_count > exp_count:
                    for _ in range(act_count - exp_count):
                        walkin_list.append({'Membership ID': mem_id, 'Name': id_to_name.get(mem_id, '未知'), 'Status': '未报名签到 (空降)'})

            df_absent = pd.DataFrame(absent_list)
            df_walkin = pd.DataFrame(walkin_list)

            # ==============================
            # --- 4. 生成 Excel 报告 ---
            # ==============================
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                if not df_absent.empty:
                    df_absent.to_excel(writer, sheet_name='该来没来(缺席)', index=False)
                else:
                    pd.DataFrame({'状态': ['全员出席！']}).to_excel(writer, sheet_name='该来没来(缺席)', index=False)

                if not df_walkin.empty:
                    df_walkin.to_excel(writer, sheet_name='来了没报名(空降)', index=False)
                else:
                    pd.DataFrame({'状态': ['无空降人员！']}).to_excel(writer, sheet_name='来了没报名(空降)', index=False)

            excel_data = output.getvalue()

            # --- 网页反馈结果 ---
            st.success("✅ 核对完成！")
            st.info(f"📊 **预计出席总人次:** {len(expected_ids)} 人次 ｜ **实际签到总人次:** {len(actual_ids)} 人次")
            
            # 显示下载按钮
            st.download_button(
                label="📥 点击下载【考勤差异报告 Excel】",
                data=excel_data,
                file_name="考勤差异报告_Output.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )
