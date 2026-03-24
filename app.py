import streamlit as st
import pandas as pd
import re
from collections import Counter
from io import BytesIO

# 设定网页标题和图标
st.set_page_config(page_title="考勤核对神器", page_icon="📋", layout="centered")

st.title("📋 活动考勤自动核对系统")
st.write("请将当天的【预计名单】和【实际签到】CSV 文件拖拽至下方，一键生成差异报告！")

# 创建左右两个上传区域
col1, col2 = st.columns(2)
with col1:
    st.subheader("1. 预计出席 (predict)")
    predict_file = st.file_uploader("上传 predict.csv", type=['csv'], key="predict")
with col2:
    st.subheader("2. 实际签到 (actual)")
    actual_file = st.file_uploader("上传 actual.csv", type=['csv'], key="actual")

# 生成报告按钮
if st.button("🚀 开始生成核对报告", type="primary", use_container_width=True):
    if predict_file is None or actual_file is None:
        st.error("⚠️ 请确保两个 CSV 文件都已上传！")
    else:
        with st.spinner("正在高速核对数据中..."):
            expected_ids = []
            actual_ids = []
            id_to_name = {}

            # --- 读取预计名单 ---
            try:
                df_predict = pd.read_csv(predict_file)
                df_predict.columns = df_predict.columns.str.strip()
                df_predict = df_predict.dropna(subset=['Membership ID'])
                for _, row in df_predict.iterrows():
                    mem_id = str(row['Membership ID']).strip()
                    name = str(row['Name']).strip()
                    expected_ids.append(mem_id)
                    id_to_name[mem_id] = name
            except Exception as e:
                st.error(f"读取预计名单失败，请检查文件格式: {e}")
                st.stop()

            # --- 读取实际名单 ---
            try:
                df_actual = pd.read_csv(actual_file, header=None)
                for item in df_actual[0]:
                    if pd.isna(item): continue
                    parts = str(item).split('|')
                    if len(parts) >= 2:
                        raw_name = parts[0].strip()
                        clean_name = re.sub(r'.*(青铜|银卡|金卡|钻石卡|Bronze|Silver|Gold|Diamond)\s*', '', raw_name).strip()
                        mem_id = parts[1].strip()
                        actual_ids.append(mem_id)
                        if mem_id not in id_to_name:
                            id_to_name[mem_id] = clean_name
            except Exception as e:
                st.error(f"读取实际名单失败，请检查文件格式: {e}")
                st.stop()

            # --- 核心核对逻辑 ---
            expected_counts = Counter(expected_ids)
            actual_counts = Counter(actual_ids)

            absent_list = []
            walkin_list = []
            all_unique_ids = set(expected_counts.keys()).union(set(actual_counts.keys()))

            for mem_id in all_unique_ids:
                exp_count = expected_counts.get(mem_id, 0)
                act_count = actual_counts.get(mem_id, 0)
                if exp_count > act_count:
                    for _ in range(exp_count - act_count):
                        absent_list.append({'Membership ID': mem_id, 'Name': id_to_name[mem_id], 'Status': '报名未到 (缺席)'})
                elif act_count > exp_count:
                    for _ in range(act_count - exp_count):
                        walkin_list.append({'Membership ID': mem_id, 'Name': id_to_name[mem_id], 'Status': '未报名签到 (空降)'})

            df_absent = pd.DataFrame(absent_list)
            df_walkin = pd.DataFrame(walkin_list)

            # --- 在内存中生成 Excel 文件 (不占用硬盘) ---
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