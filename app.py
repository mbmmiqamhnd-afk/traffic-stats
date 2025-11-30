import streamlit as st
import pandas as pd
import io

# ==========================================
# 網頁設定
# ==========================================
st.set_page_config(page_title="交通違規統計戰情室", layout="wide", page_icon="🚓")

st.title("🚓 龍潭分局交通組 - 自動化統計戰情室")
st.markdown("""
### 📢 使用說明
1. 請點擊下方區塊，**一次選取 6 個檔案** (本期/本年/去年 的「自選匯出」與「footman」)。
2. 系統會自動辨識檔名中的 `(1)`, `(2)`, `footman` 等關鍵字。
3. 自動排除警備隊、將交通組更名為科技執法、整合行人專案數據。
4. 分析完成後，點擊按鈕下載報表。
""")

# ==========================================
# 檔案上傳區
# ==========================================
uploaded_files = st.file_uploader("請將 6 個檔案拖曳至此", accept_multiple_files=True, type=['xlsx', 'xls', 'csv'])

# ==========================================
# 核心邏輯函數
# ==========================================

def smart_read(file_obj, filename):
    try:
        file_obj.seek(0)
        # 讀取前20行找表頭
        if filename.endswith(('.xls', '.xlsx')):
            df_temp = pd.read_excel(file_obj, header=None, nrows=20)
        else:
            df_temp = pd.read_csv(file_obj, header=None, nrows=20, encoding='utf-8')

        header_idx = -1
        for i, row in df_temp.iterrows():
            if '單位' in row.astype(str).values:
                header_idx = i
                break
        if header_idx == -1: header_idx = 3 # fallback

        file_obj.seek(0)
        if filename.endswith(('.xls', '.xlsx')):
            df = pd.read_excel(file_obj, header=header_idx)
        else:
            df = pd.read_csv(file_obj, header=header_idx)
            
        df.columns = [str(c).strip() for c in df.columns]
        if '單位' not in df.columns:
            match = [c for c in df.columns if '單位' in c]
            if match: df.rename(columns={match[0]: '單位'}, inplace=True)
            else: return pd.DataFrame(columns=['單位'])

        return df
    except:
        return pd.DataFrame(columns=['單位'])

def clean_df(df):
    if df.empty: return pd.DataFrame(columns=['單位'])
    df = df[~df['單位'].isin(['合計', '總計', '小計', 'nan'])].dropna(subset=['單位']).copy()
    df['單位'] = df['單位'].astype(str).str.strip()
    
    for col in df.columns:
        if col != '單位':
            if df[col].dtype == 'object':
                df[col] = df[col].astype(str).str.replace(',', '').str.replace('nan', '0')
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
            else:
                df[col] = df[col].fillna(0)
    return df

def process_period_data(file_map, key_gen, key_foot, suffix):
    file_gen = file_map.get(key_gen)
    if not file_gen:
        st.warning(f"⚠️ 缺少一般報表: {suffix} (將以 0 計算)")
        df_gen = pd.DataFrame(columns=['單位'])
    else:
        df_gen = clean_df(smart_read(file_gen['file'], file_gen['name']))
    
    if df_gen.empty:
        res = pd.DataFrame(columns=['單位'])
    else:
        res = pd.DataFrame()
        res['單位'] = df_gen['單位']
    
    cols = df_gen.columns if not df_gen.empty else []
    
    dui = [c for c in cols if str(c).startswith('35條')] + [c for c in ['73條2項','73條3項'] if c in cols]
    red = [c for c in cols if str(c).startswith('53條')]
    speed = [c for c in cols if str(c).startswith('43條')]
    yield_ped = [c for c in cols if str(c).startswith('44條') or str(c).startswith('48條')]

    res[f'酒駕_{suffix}'] = df_gen[dui].sum(axis=1) if not df_gen.empty else 0
    res[f'闖紅燈_{suffix}'] = df_gen[red].sum(axis=1) if not df_gen.empty else 0
    res[f'嚴重超速_{suffix}'] = df_gen[speed].sum(axis=1) if not df_gen.empty else 0
    res[f'車不讓人_{suffix}'] = df_gen[yield_ped].sum(axis=1) if not df_gen.empty else 0

    file_foot = file_map.get(key_foot)
    res[f'行人違規_{suffix}'] = 0
    
    if file_foot:
        df_foot = clean_df(smart_read(file_foot['file'], file_foot['name']))
        if not df_foot.empty and not res.empty:
            ped_col = next((c for c in df_foot.columns if '78' in str(c)), None)
            if ped_col:
                temp = res[['單位']].merge(df_foot[['單位', ped_col]], on='單位', how='left')
                res[f'行人違規_{suffix}'] = temp[ped_col].fillna(0)

    res[f'行人違規_{suffix}'] = res[f'行人違規_{suffix}'].fillna(0)
    return res

# ==========================================
# 主程式執行
# ==========================================

if uploaded_files:
    if st.button("🚀 開始分析", type="primary"):
        with st.spinner('正在計算數據，請稍候...'):
            try:
                # 1. 檔案分類
                file_map = {}
                for uploaded_file in uploaded_files:
                    filename = uploaded_file.name
                    is_footman = 'footman' in filename.lower()
                    if '(2)' in filename: period = 'last'
                    elif '(1)' in filename: period = 'curr'
                    else: period = 'week'
                    
                    key = f"{period}_{'foot' if is_footman else 'gen'}"
                    file_map[key] = {'file': uploaded_file, 'name': filename}
                
                # 2. 處理資料
                df_week = process_period_data(file_map, 'week_gen', 'week_foot', '本期')
                df_curr = process_period_data(file_map, 'curr_gen', 'curr_foot', '本年')
                df_last = process_period_data(file_map, 'last_gen', 'last_foot', '去年')

                # 3. 合併
                for df in [df_week, df_curr, df_last]:
                    if '單位' not in df.columns: df['單位'] = pd.Series(dtype='str')

                full = df_curr.merge(df_last, on='單位', how='outer').merge(df_week, on='單位', how='left').fillna(0)

                # 4. 單位對照與篩選
                unit_map = {
                    '龍潭交通分隊': '交通分隊', '交通組': '科技執法', '聖亭派出所': '聖亭所', 
                    '龍潭派出所': '龍潭所', '中興派出所': '中興所', '石門派出所': '石門所', 
                    '高平派出所': '高平所', '三和派出所': '三和所'
                }
                full['Target_Unit'] = full['單位'].map(unit_map)
                final = full[full['Target_Unit'].notna()].copy()

                if final.empty:
                    st.error("❌ 無法產生報表，請確認檔案內容或單位名稱是否正確。")
                else:
                    # 5. 計算比較與合計
                    cats = ['酒駕', '闖紅燈', '嚴重超速', '車不讓人', '行人違規']
                    for c in cats:
                        final[f'{c}_比較'] = final[f'{c}_本年'] - final[f'{c}_去年']

                    num_cols = final.columns.drop(['單位', 'Target_Unit'])
                    total_row = final[num_cols].sum().to_frame().T
                    total_row['Target_Unit'] = '合計'
                    result = pd.concat([total_row, final], ignore_index=True)

                    # 排序
                    order = ['合計', '科技執法', '交通分隊', '聖亭所', '龍潭所', '中興所', '石門所', '高平所', '三和所']
                    result['Target_Unit'] = pd.Categorical(result['Target_Unit'], categories=order, ordered=True)
                    result = result.sort_values('Target_Unit')
                    result['Target_Unit'] = result['Target_Unit'].astype(str)

                    # 整理欄位
                    cols_out = ['Target_Unit']
                    for p in ['本期', '本年', '去年', '比較']:
                        for c in cats:
                            cols_out.append(f'{c}_{p}')

                    final_table = result[cols_out].copy()
                    final_table.rename(columns={'Target_Unit': '單位'}, inplace=True)
                    
                    try:
                        final_table.iloc[:, 1:] = final_table.iloc[:, 1:].astype(int)
                    except: pass

                    # 6. 顯示結果
                    st.success("✅ 分析完成！")
                    st.dataframe(final_table, use_container_width=True)

                    csv = final_table.to_csv(index=False).encode('utf-8-sig')
                    st.download_button(
                        label="📥 下載 CSV 報表",
                        data=csv,
                        file_name='交通違規統計表.csv',
                        mime='text/csv',
                    )
            except Exception as e:
                st.error(f"發生錯誤：{e}")