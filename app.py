import os
import sys
import uuid
import re
import io
import json
from collections import Counter
from flask import Flask, request, jsonify, render_template, send_from_directory, send_file
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.io as pio
import xlsxwriter
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

# Flask 애플리케이션 초기화
app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Export Data')
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# -------------------------------------------------------------------
# 1. 헬퍼 및 유틸리티 함수 (기존 streamlit_app.py 마이그레이션)
# -------------------------------------------------------------------

def parse_and_group_columns(columns):
    metadata_kws = ['accession', 'description', 'coverage', 'peptide', 'psm', 'mw', 'pi', 'function', '#', 'aa']
    data_cols = [c for c in columns if not any(kw in str(c).lower() for kw in metadata_kws)]
    
    dt_cond_map = {}
    for c in data_cols:
        c_str = str(c)
        if ':' in c_str:
            dt, cond = c_str.rsplit(':', 1)
        elif ' - ' in c_str:
            dt, cond = c_str.rsplit(' - ', 1)
        elif '-' in c_str:
            dt, cond = c_str.rsplit('-', 1)
        elif '_' in c_str:
            dt, cond = c_str.rsplit('_', 1)
        else:
            words = c_str.split()
            if len(words) > 1:
                dt = " ".join(words[:-1])
                cond = words[-1]
            else:
                dt = "Unknown Data Type"
                cond = c_str
                
        dt = dt.strip()
        cond = cond.strip()
        
        if dt not in dt_cond_map:
            dt_cond_map[dt] = {}
        dt_cond_map[dt][cond] = c_str
        
    return dt_cond_map

def preprocess_dataframe(df, extract_cols):
    df_filtered = df.copy()
    for col in extract_cols:
        if col in df_filtered.columns:
            df_filtered[col] = df_filtered[col].replace('-', np.nan)
            df_filtered[col] = pd.to_numeric(df_filtered[col], errors='coerce')
            df_filtered[col] = df_filtered[col].fillna(0.000001)
            df_filtered[col] = df_filtered[col].replace(0, 0.000001)
    return df_filtered

def get_go_keywords(text_series, extra_stopwords=None):
    stopwords = {
        'the', 'is', 'in', 'at', 'of', 'and', 'a', 'to', 'for', 'with', 'as', 'by', 'on', 'an', 
        'from', 'which', 'that', 'are', 'this', 'it', 'be', 'or', 'has', 'have', 'can', 'may',
        'protein', 'function', 'putative', 'uncharacterized', 'involved', 'type', 'activity', 'cell'
    }
    if extra_stopwords:
        stopwords.update({str(w).lower() for w in extra_stopwords})
        
    all_words = []
    for text in text_series.dropna():
        words = re.findall(r'[a-z]+', str(text).lower())
        filtered_words = [w for w in words if w not in stopwords and len(w) > 2]
        all_words.extend(filtered_words)
        
    return Counter(all_words)

def generate_short_desc(df):
    df_new = df.copy()
    if 'Description' in df_new.columns:
        def extract_short(desc):
            s = str(desc)
            if ' OS=' in s:
                s = s.split(' OS=')[0]
            if ' OX=' in s:
                s = s.split(' OX=')[0]
            return s.strip()
            
        df_new['short'] = df_new['Description'].apply(extract_short)
        
        cols = df_new.columns.tolist()
        desc_idx = cols.index('Description')
        if 'short' in cols:
            cols.remove('short')
            cols.insert(desc_idx + 1, 'short')
            df_new = df_new[cols]
        
    return df_new

def normalize_text(s):
    if pd.isna(s) or str(s).strip() == '':
        return ''
    s = str(s).lower().strip()
    s = re.sub(r'[^a-z0-9\s\-]', '', s)
    s = re.sub(r'\s+', ' ', s)
    return s.strip()

def get_default_master_files():
    candidates = []
    for f in os.listdir('.'):
        if ('원료' in f or 'master' in f.lower()) and f.endswith(('.xlsx', '.xls', '.csv')):
            if "중국기사용화장품원료목록" in f:
                continue
            candidates.append(f)
    default_name = "중국기사용화장품원료_cleanup ver..xlsx"
    if os.path.exists(default_name) and default_name not in candidates:
        candidates.insert(0, default_name)
    return candidates

def load_cosmetic_master(file_path):
    if file_path.endswith('.csv'):
        try:
            df = pd.read_csv(file_path, encoding='utf-8')
        except UnicodeDecodeError:
            df = pd.read_csv(file_path, encoding='cp949')
    else:
        df = pd.read_excel(file_path)
    
    drop_kws = ['최고 역사 사용량']
    drop_cols = [c for c in df.columns if any(kw in str(c) for kw in drop_kws)]
    df = df.drop(columns=drop_cols, errors='ignore')
    
    inci_col = None
    for c in df.columns:
        if 'inci' in str(c).lower() or '영문' in str(c):
            inci_col = c
            break
    if inci_col is None and len(df.columns) >= 3:
        inci_col = df.columns[2]
    
    if inci_col:
        df['정규화명'] = df[inci_col].apply(normalize_text)
    else:
        df['정규화명'] = ''
    return df, inci_col

def extract_base_name(row):
    text = ''
    if 'short' in row.index and pd.notna(row.get('short')) and str(row.get('short', '')).strip():
        text = str(row['short']).strip()
    elif 'Description' in row.index and pd.notna(row.get('Description')):
        text = str(row['Description'])
        if ' OS=' in text:
            text = text.split(' OS=')[0]
        if ' OX=' in text:
            text = text.split(' OX=')[0]
        text = text.strip()
    return text

def simplify_protein_name(base):
    if not base:
        return ''
    s = base
    patterns = [
        r'\s*isoform\s+\S+', r'\s*chain\s*\S*', r'\s*subunit\s*\S*',
        r'\s*precursor', r'\s*fragment', r'\s*variant\s*\S*',
        r'\s*homolog\s*\S*', r'\s*-like\s*\S*', r'\s*type\s+\S+',
        r'\s*\(.*?\)', r'\s*\[.*?\]'
    ]
    for p in patterns:
        s = re.sub(p, '', s, flags=re.IGNORECASE)
    s = re.sub(r'\s+', ' ', s).strip()
    return s

def build_derivative_candidates(row):
    candidates = set()
    base = str(row.get('Base_Name', ''))
    simplified = str(row.get('Simplified_Name', ''))
    
    for name in [base, simplified]:
        if not name:
            continue
        candidates.add(name.upper())
        words = name.split()
        if len(words) >= 2:
            candidates.add(words[0].upper())
        suffix_map = {
            'collagen': 'HYDROLYZED COLLAGEN',
            'keratin': 'HYDROLYZED KERATIN',
            'elastin': 'HYDROLYZED ELASTIN',
            'fibronectin': 'FIBRONECTIN',
            'albumin': 'ALBUMIN', 'catalase': 'CATALASE',
            'superoxide dismutase': 'SUPEROXIDE DISMUTASE',
            'hyaluroni': 'HYALURONIC ACID', 'transferrin': 'TRANSFERRIN',
            'lysozyme': 'LYSOZYME', 'lactoferrin': 'LACTOFERRIN',
        }
        name_lower = name.lower()
        for k, v in suffix_map.items():
            if k in name_lower:
                candidates.add(v)
    candidates.discard('')
    return '|'.join(sorted(candidates)) if candidates else ''

def classify_ingredient(inci_name):
    if not inci_name or pd.isna(inci_name):
        return '미분류'
    s = str(inci_name).lower()
    if any(k in s for k in ['peptide', 'tripeptide', 'hexapeptide', 'oligopeptide', 'dipeptide']):
        return 'Peptide'
    if any(k in s for k in ['protein', 'collagen', 'keratin', 'elastin', 'albumin', 'casein', 'silk']):
        return 'Protein/Peptide'
    if any(k in s for k in ['extract', 'flower', 'leaf', 'root', 'bark', 'seed', 'fruit']):
        return 'Plant Extract'
    if any(k in s for k in ['ferment', 'lactobacillus', 'saccharomyces', 'bifida']):
        return 'Ferment/Biotech'
    if any(k in s for k in ['acid', 'hyaluronic', 'glycolic', 'salicylic', 'ascorb']):
        return 'Acid/Active'
    if any(k in s for k in ['oil', 'butter', 'wax', 'fatty']):
        return 'Oil/Lipid'
    if any(k in s for k in ['vitamin', 'tocopherol', 'retinol', 'niacin']):
        return 'Vitamin'
    return '기타'

def run_second_match(kw_df, master_df, inci_col):
    master_norm = master_df[['정규화명']].copy()
    if inci_col:
        master_norm['INCI_orig'] = master_df[inci_col]
    else:
        master_norm['INCI_orig'] = ''
    master_norm = master_norm[master_norm['정규화명'] != ''].drop_duplicates(subset='정규화명')
    norm_set = set(master_norm['정규화명'].tolist())
    norm_to_inci = dict(zip(master_norm['정규화명'], master_norm['INCI_orig']))
    
    results = []
    for _, row in kw_df.iterrows():
        r = {
            'Accession': row.get('Accession', ''),
            'Description': row.get('Description', ''),
            'short': row.get('short', ''),
            'Base_Name': row.get('Base_Name', ''),
            'Simplified_Name': row.get('Simplified_Name', ''),
            'Candidate_Cosmetic_Name': row.get('Candidate_Cosmetic_Name', ''),
            'Match_INCI': '', 'Match_Type': 'no_match',
            'Usable_Flag': 'N', 'Comment': ''
        }
        
        norm_simp = normalize_text(row.get('Simplified_Name', ''))
        norm_base = normalize_text(row.get('Base_Name', ''))
        candidates = str(row.get('Candidate_Cosmetic_Name', '')).split('|')
        
        # Step 1: exact_simplified_match
        if norm_simp and norm_simp in norm_set:
            r['Match_INCI'] = norm_to_inci.get(norm_simp, '')
            r['Match_Type'] = 'exact_simplified_match'
            r['Usable_Flag'] = 'Y'
            r['Comment'] = 'Simplified Name 정확 일치'
        # Step 2: exact_base_match
        elif norm_base and norm_base in norm_set:
            r['Match_INCI'] = norm_to_inci.get(norm_base, '')
            r['Match_Type'] = 'exact_base_match'
            r['Usable_Flag'] = 'Y'
            r['Comment'] = 'Base Name 정확 일치'
        # Step 3: derivative_candidate_match
        else:
            matched_cand = False
            for cand in candidates:
                cand_norm = normalize_text(cand)
                if cand_norm and cand_norm in norm_set:
                    r['Match_INCI'] = norm_to_inci.get(cand_norm, '')
                    r['Match_Type'] = 'derivative_candidate_match'
                    r['Usable_Flag'] = 'Y'
                    r['Comment'] = f'파생 후보 "{cand}" 일치'
                    matched_cand = True
                    break
            # Step 4: broad_contains_match
            if not matched_cand and norm_simp:
                for mn, inci_orig in norm_to_inci.items():
                    if norm_simp in mn or mn in norm_simp:
                        r['Match_INCI'] = inci_orig
                        r['Match_Type'] = 'broad_contains_match'
                        r['Usable_Flag'] = 'Y (검토 필요)'
                        r['Comment'] = '부분 포함 매칭 (수동 검토 권장)'
                        break
        results.append(r)
    return pd.DataFrame(results)

def generate_pptx_report(summary_df, top_items_list, rep_up_df, rep_dn_df, kw_up, kw_dn):
    prs = Presentation()
    
    # 1. Title Slide
    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = "다중 엑셀 메타 분석 리포트"
    title_slide.placeholders[1].text = "단백질 발현량 처리 전후(Treat) 중심 주요 마커 검토"
    
    # 2. Summary Slide (Stacked Bar Native Chart)
    slide_summary = prs.slides.add_slide(prs.slide_layouts[5])
    slide_summary.shapes.title.text = "[Insight 1] 처리 후 파일별 전체 변화(FC) 규제 요약"
    
    if not summary_df.empty:
        chart_data = CategoryChartData()
        files = summary_df['File'].unique()
        chart_data.categories = files
        
        up_counts = []
        dn_counts = []
        for f in files:
            u_val = summary_df[(summary_df['File'] == f) & (summary_df['Direction'] == 'Up-regulated')]['Count'].sum()
            d_val = summary_df[(summary_df['File'] == f) & (summary_df['Direction'] == 'Down-regulated')]['Count'].sum()
            up_counts.append(u_val)
            dn_counts.append(d_val)
            
        chart_data.add_series('Up-regulated', up_counts)
        chart_data.add_series('Down-regulated', dn_counts)
        
        x, y, cx, cy = Inches(1), Inches(1.5), Inches(8), Inches(5.5)
        chart = slide_summary.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data
        ).chart
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        
    # 3. Tables Slide (Repeated Genes)
    slide_rep = prs.slides.add_slide(prs.slide_layouts[5])
    slide_rep.shapes.title.text = "[Insight 3] 공통 반복 출현 단골 유전자 (Repeated)"
    
    x_up, y_up, cx_up, cy_up = Inches(0.5), Inches(1.5), Inches(4), Inches(0.5)
    x_dn, y_dn, cx_dn, cy_dn = Inches(5.0), Inches(1.5), Inches(4), Inches(0.5)
    
    def add_table_to_slide(slide, df, title, x, y, cx, cy, max_rows=12):
        tb_shape = slide.shapes.add_table(min(len(df)+1, max_rows+1), 2, x, y, cx, cy).table
        tb_shape.cell(0,0).text = title
        tb_shape.cell(0,1).text = "출현 빈도수"
        
        for idx_row, (_, row) in enumerate(df.head(max_rows).iterrows()):
            tb_shape.cell(idx_row+1, 0).text = str(row['Gene'])[:30]
            tb_shape.cell(idx_row+1, 1).text = str(row['Occurrences'])
            
    if not rep_up_df.empty:
        add_table_to_slide(slide_rep, rep_up_df, "Up-regulated (Top 반복)", x_up, y_up, cx_up, cy_up)
    if not rep_dn_df.empty:
        add_table_to_slide(slide_rep, rep_dn_df, "Down-regulated (Top 반복)", x_dn, y_dn, cx_dn, cy_dn)
        
    # 4. Keywords Slide
    slide_kw = prs.slides.add_slide(prs.slide_layouts[5])
    slide_kw.shapes.title.text = "[Insight 4] 대통합 유사 기능 군집화 트렌드"
    
    if kw_up is not None and not kw_up.empty:
        c_data = CategoryChartData()
        c_data.categories = kw_up['Keyword'].tolist()
        c_data.add_series('Up Freq', kw_up['Frequency'].tolist())
        x, y, cx, cy = Inches(0.5), Inches(1.5), Inches(4.5), Inches(5.5)
        chart = slide_kw.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, x, y, cx, cy, c_data).chart
        chart.has_legend = False
        
    if kw_dn is not None and not kw_dn.empty:
        c_data2 = CategoryChartData()
        c_data2.categories = kw_dn['Keyword'].tolist()
        c_data2.add_series('Down Freq', kw_dn['Frequency'].tolist())
        x, y, cx, cy = Inches(5.2), Inches(1.5), Inches(4.5), Inches(5.5)
        chart2 = slide_kw.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, x, y, cx, cy, c_data2).chart
        chart2.has_legend = False

    output = io.BytesIO()
    prs.save(output)
    return output.getvalue()

# -------------------------------------------------------------------
# 2. Flask REST API 라우트
# -------------------------------------------------------------------

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/default-masters')
def get_default_masters():
    masters = get_default_master_files()
    return jsonify({'masters': masters})

@app.route('/api/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': '업로드할 파일이 없습니다.'}), 400
        
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '파일명이 올바르지 않습니다.'}), 400
        
    ext = os.path.splitext(file.filename)[1].lower()
    if ext not in ['.csv', '.xlsx', '.xls']:
        return jsonify({'error': '지원하지 않는 파일 형식입니다. (CSV, XLSX, XLS만 허용)'}), 400
        
    file_id = str(uuid.uuid4())
    filename = f"raw_{file_id}{ext}"
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(file_path)
    
    try:
        sheet_names = []
        if ext in ['.xlsx', '.xls']:
            xls = pd.ExcelFile(file_path)
            sheet_names = xls.sheet_names
            df = pd.read_excel(xls, sheet_name=sheet_names[0])
        else:
            try:
                df = pd.read_csv(file_path, encoding='utf-8')
            except UnicodeDecodeError:
                df = pd.read_csv(file_path, encoding='cp949')
                
        dt_cond_map = parse_and_group_columns(df.columns)
        
        # 5행 미리보기 준비 (JSON 직렬화 가능한 형태로)
        preview_data = df.head(5).fillna('').to_dict(orient='records')
        preview_cols = df.columns.tolist()
        
        return jsonify({
            'file_id': file_id,
            'filename': file.filename,
            'sheet_names': sheet_names,
            'column_grouping': dt_cond_map,
            'preview_columns': preview_cols,
            'preview_data': preview_data
        })
    except Exception as e:
        if os.path.exists(file_path):
            os.remove(file_path)
        return jsonify({'error': f'파일 분석 에러: {str(e)}'}), 500

@app.route('/api/single-analysis', methods=['POST'])
def single_analysis():
    data = request.json
    file_id = data.get('file_id')
    sheet_name = data.get('sheet_name')
    data_type = data.get('data_type')
    control_group = data.get('control_group')
    experimental_groups = data.get('experimental_groups')
    cell_normalization = data.get('cell_normalization', {}) # cond: {use_norm: bool, cell_count: float}
    
    # 히트맵/검색/인사이트 옵션들
    heatmap_mode = data.get('heatmap_mode', '절대값 Top N (상하위 극단치)')
    abs_n = int(data.get('abs_n', 50))
    up_n = int(data.get('up_n', 10))
    down_n = int(data.get('down_n', 10))
    search_kw = data.get('search_kw', '')
    top_n = int(data.get('top_n', 10))
    up_stopwords = data.get('up_stopwords', [])
    down_stopwords = data.get('down_stopwords', [])
    
    if not file_id or not data_type or not control_group or not experimental_groups:
        return jsonify({'error': '필수 매개변수가 누락되었습니다.'}), 400
        
    # 파일 탐색
    file_path = None
    for f in os.listdir(app.config['UPLOAD_FOLDER']):
        if f.startswith(f"raw_{file_id}"):
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], f)
            break
            
    if not file_path:
        return jsonify({'error': '업로드된 파일을 찾을 수 없습니다. 다시 업로드해주세요.'}), 400
        
    try:
        # 1. 파일 로드
        ext = os.path.splitext(file_path)[1].lower()
        if ext in ['.xlsx', '.xls']:
            xls = pd.ExcelFile(file_path)
            df_raw = pd.read_excel(xls, sheet_name=sheet_name if sheet_name else xls.sheet_names[0])
        else:
            try:
                df_raw = pd.read_csv(file_path, encoding='utf-8')
            except UnicodeDecodeError:
                df_raw = pd.read_csv(file_path, encoding='cp949')
                
        # 2. 컬럼 매핑
        dt_cond_map = parse_and_group_columns(df_raw.columns)
        condition_dict = dt_cond_map.get(data_type, {})
        
        control_col = condition_dict.get(control_group)
        exp_cols = [condition_dict.get(exp) for exp in experimental_groups]
        required_cols = [control_col] + exp_cols
        
        if not control_col or None in exp_cols:
            return jsonify({'error': '선택된 그룹의 일부 컬럼을 찾을 수 없습니다.'}), 400
            
        # 3. 결측치 체크
        missing_or_dash = 0
        missing_mask = pd.Series(False, index=df_raw.index)
        for c in required_cols:
            if c in df_raw.columns:
                is_missing = df_raw[c].isna() | df_raw[c].astype(str).isin(['-', 'None', '', 'nan'])
                missing_or_dash += is_missing.sum()
                missing_mask |= is_missing
                
        # 4. 전처리
        df_cleaned = preprocess_dataframe(df_raw, required_cols)
        df_cleaned['_has_missing'] = missing_mask.values
        n_missing_rows = int(missing_mask.sum())
        
        # 5. 세포 수 정규화 데이터 생성
        df_normalized = df_cleaned.copy()
        any_norm_applied = False
        
        # Validation for division by zero
        zero_value_conds = []
        for cond, norm_opt in cell_normalization.items():
            if norm_opt.get('use_norm') and float(norm_opt.get('cell_count', 0.0)) == 0.0:
                zero_value_conds.append(cond.replace('~', '-'))
                
        if zero_value_conds:
            return jsonify({'error': f'세포 수가 0으로 지정되었습니다. 에러 우려가 있으므로 분석이 차단되었습니다. 대상 그룹: {", ".join(zero_value_conds)}'}), 400
            
        # 정규화 적용
        if cell_normalization.get(control_group, {}).get('use_norm') and float(cell_normalization[control_group].get('cell_count', 0)) > 0:
            df_normalized[control_col] = df_normalized[control_col] / float(cell_normalization[control_group]['cell_count'])
            any_norm_applied = True
            
        for exp_name, exp_orig_col in zip(experimental_groups, exp_cols):
            if cell_normalization.get(exp_name, {}).get('use_norm') and float(cell_normalization[exp_name].get('cell_count', 0)) > 0:
                df_normalized[exp_orig_col] = df_normalized[exp_orig_col] / float(cell_normalization[exp_name]['cell_count'])
                any_norm_applied = True
                
        # 6. RAW 분석 & NORMALIZED 분석 각각 수행
        def perform_analysis_logic(df_data, title_prefix):
            # Log2FC 컬럼 계산
            l2fc_columns = []
            safe_exp_names = [name.replace('~', '-') for name in experimental_groups]
            
            for exp_c, safe_exp in zip(exp_cols, safe_exp_names):
                fc_vals = df_data[exp_c] / df_data[control_col]
                col_name = f"Log2FC_{safe_exp}"
                df_data[col_name] = np.log2(fc_vals)
                l2fc_columns.append(col_name)
                
            # 결측치 제거 랭킹용
            df_ranking = df_data[~df_data['_has_missing']].copy()
            df_ranking['Mean_L2FC'] = df_ranking[l2fc_columns].mean(axis=1)
            
            # 히트맵 탑 데이터 선택
            if heatmap_mode == "절대값 Top N (상하위 극단치)":
                df_ranking['Max_Abs_L2FC'] = df_ranking[l2fc_columns].abs().max(axis=1)
                top_var_df = df_ranking.sort_values(by='Max_Abs_L2FC', ascending=False).head(abs_n)
                top_var_df = top_var_df.sort_values(by='Mean_L2FC', ascending=False)
            else:
                up_df = df_ranking[df_ranking['Mean_L2FC'] > 0].sort_values(by='Mean_L2FC', ascending=False).head(up_n)
                down_df = df_ranking[df_ranking['Mean_L2FC'] < 0].sort_values(by='Mean_L2FC', ascending=True).head(down_n)
                top_var_df = pd.concat([up_df, down_df])
                top_var_df = top_var_df.sort_values(by='Mean_L2FC', ascending=False)
                
            # 히트맵 레이블 설정
            if 'Description' in top_var_df.columns:
                labels = top_var_df['Description'].apply(lambda x: str(x).split(' OS=')[0].split(' OX=')[0][:40].strip() + '...')
            elif 'Accession' in top_var_df.columns:
                labels = top_var_df['Accession'].apply(lambda x: str(x))
            else:
                labels = [f"Protein {i}" for i in range(len(top_var_df))]
                
            heatmap_data = top_var_df[l2fc_columns].set_index(labels)
            heatmap_data.columns = safe_exp_names
            
            # 히트맵 시각화 Plotly JSON
            total_markers = len(top_var_df)
            fig_heat = px.imshow(
                heatmap_data, 
                aspect="auto", 
                color_continuous_scale="RdBu_r", 
                color_continuous_midpoint=0,
                title=f"Log2FC Heatmap ({total_markers} Markers) - {title_prefix}",
                height=max(500, total_markers * 16)
            )
            fig_heat_json = pio.to_json(fig_heat)
            
            # 특정 유전자 검색 바 차트
            fig_bar_json = None
            if search_kw:
                mask = pd.Series(False, index=df_data.index)
                if 'Description' in df_data.columns:
                    mask |= df_data['Description'].str.contains(search_kw, case=False, na=False)
                if 'Accession' in df_data.columns:
                    mask |= df_data['Accession'].str.contains(search_kw, case=False, na=False)
                search_res = df_data[mask]
                
                if not search_res.empty:
                    marker_data = search_res.iloc[0]
                    marker_desc = marker_data['Description'] if 'Description' in df_data.columns else marker_data.name
                    
                    x_labels = [control_group.replace('~', '-')] + safe_exp_names
                    plot_y = marker_data[required_cols].values
                    
                    fig_bar = px.bar(
                        x=x_labels, 
                        y=plot_y,
                        title=f"마커 패턴: {str(marker_desc)[:45]}...",
                        labels={'x': '조건', 'y': '발현량(Expression)'},
                        color=x_labels,
                        color_discrete_sequence=px.colors.qualitative.Pastel
                    )
                    fig_bar.update_layout(showlegend=False)
                    fig_bar_json = pio.to_json(fig_bar)
                    
            # 7. 단백질 기능 분석 및 Up/Down 테이블
            insight_experiments = []
            
            for idx, (exp_orig_name, safe_exp) in enumerate(zip(experimental_groups, safe_exp_names)):
                exp_c = exp_cols[idx]
                l2fc_col = l2fc_columns[idx]
                fc_ratio_col = f"Ratio ({safe_exp}/{control_group.replace('~', '-')})"
                
                df_data[fc_ratio_col] = df_data[exp_c] / df_data[control_col]
                df_ranking[fc_ratio_col] = df_ranking[exp_c] / df_ranking[control_col]
                df_sorted = df_ranking.sort_values(by=l2fc_col, ascending=False)
                
                up_reg = df_sorted.head(top_n).copy()
                down_reg = df_sorted.tail(top_n).sort_values(by=l2fc_col, ascending=True).copy()
                
                display_cols = []
                if 'Accession' in df_data.columns: display_cols.append('Accession')
                if 'Description' in df_data.columns: display_cols.append('Description')
                display_cols += [fc_ratio_col, l2fc_col, exp_c, control_col]
                
                up_table = up_reg[display_cols].fillna('').to_dict(orient='records')
                down_table = down_reg[display_cols].fillna('').to_dict(orient='records')
                
                # 기능 분석 (Functional Enrichment Chart)
                up_go_json = None
                dn_go_json = None
                
                if 'Function' in df_data.columns:
                    base_up_kws = get_go_keywords(df_sorted.head(100)['Function'])
                    base_dn_kws = get_go_keywords(df_sorted.tail(100)['Function'])
                    
                    up_top_opts = [k for k, v in base_up_kws.most_common(50)]
                    dn_top_opts = [k for k, v in base_dn_kws.most_common(50)]
                    
                    final_up_kws = get_go_keywords(df_sorted.head(100)['Function'], extra_stopwords=up_stopwords)
                    final_dn_kws = get_go_keywords(df_sorted.tail(100)['Function'], extra_stopwords=down_stopwords)
                    
                    if final_up_kws:
                        up_df = pd.DataFrame(final_up_kws.most_common(10), columns=['Keyword', 'Frequency'])
                        fig_up_go = px.bar(up_df, x='Frequency', y='Keyword', orientation='h', title=f"Up-Regulated Keywords ({safe_exp})", color='Frequency', color_continuous_scale='Reds')
                        fig_up_go.update_layout(yaxis={'categoryorder':'total ascending'})
                        up_go_json = pio.to_json(fig_up_go)
                        
                    if final_dn_kws:
                        down_df = pd.DataFrame(final_dn_kws.most_common(10), columns=['Keyword', 'Frequency'])
                        fig_dn_go = px.bar(down_df, x='Frequency', y='Keyword', orientation='h', title=f"Down-Regulated Keywords ({safe_exp})", color='Frequency', color_continuous_scale='Blues')
                        fig_dn_go.update_layout(yaxis={'categoryorder':'total ascending'})
                        dn_go_json = pio.to_json(fig_dn_go)
                else:
                    up_top_opts = []
                    dn_top_opts = []
                    
                insight_experiments.append({
                    'experiment_name': safe_exp,
                    'up_regulated_table': up_table,
                    'down_regulated_table': down_table,
                    'up_go_chart': up_go_json,
                    'down_go_chart': dn_go_json,
                    'up_keyword_options': up_top_opts,
                    'down_keyword_options': dn_top_opts
                })
                
            return {
                'heatmap_chart': fig_heat_json,
                'search_bar_chart': fig_bar_json,
                'experiments': insight_experiments,
                'l2fc_columns': l2fc_columns,
                'display_columns': display_cols if 'display_cols' in locals() else [],
                'df_complete': df_data,
                'df_ranking': df_ranking
            }
            
        # RAW 분석 실행
        raw_res = perform_analysis_logic(df_cleaned, "Raw")
        # 정규화 분석 실행
        norm_res = perform_analysis_logic(df_normalized, "Normalized")
        
        # 8. 전방위 엑셀 통합본 다운로드 파일 생성
        export_filename = f"Analyzed_Results_{file_id}.xlsx"
        export_path = os.path.join(app.config['UPLOAD_FOLDER'], export_filename)
        
        with pd.ExcelWriter(export_path, engine='xlsxwriter') as writer:
            workbook = writer.book
            short_fmt = workbook.add_format({'bg_color': '#FFFACD'})
            header_fmt = workbook.add_format({'bold': True, 'bg_color': '#D9E1F2', 'border': 1})
            value_fmt = workbook.add_format({'text_wrap': True, 'valign': 'top'})
            
            # --- Sheet 1: Summary ---
            summary_items = [
                ('분석 파일명', os.path.basename(file_path)),
                ('시트명', sheet_name if sheet_name else '(단일 시트)'),
                ('데이터 유형', data_type),
                ('대조군 (Control)', control_group),
                ('실험군 (Treatment)', ', '.join(experimental_groups)),
                ('전체 단백질/유전자 수', str(len(df_cleaned))),
                ('결측치 포함 행 수', str(n_missing_rows)),
                ('히트맵 마커 수', str(abs_n if heatmap_mode == "절대값 Top N (상하위 극단치)" else (up_n + down_n))),
            ]
            summary_df = pd.DataFrame(summary_items, columns=['항목', '값'])
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
            ws_sum = writer.sheets['Summary']
            ws_sum.set_column('A:A', 25)
            ws_sum.set_column('B:B', 60)
            for r_idx in range(len(summary_df)):
                ws_sum.write(r_idx + 1, 0, summary_items[r_idx][0], value_fmt)
                ws_sum.write(r_idx + 1, 1, summary_items[r_idx][1], value_fmt)
            ws_sum.write(0, 0, '항목', header_fmt)
            ws_sum.write(0, 1, '값', header_fmt)
            
            # --- Sheet 2: All_Data ---
            # 원본 데이터 + Log2FC, Ratio 컬럼
            all_data_export = generate_short_desc(raw_res['df_complete'])
            all_data_export.to_excel(writer, sheet_name='All_Data', index=False)
            ws_all = writer.sheets['All_Data']
            if 'short' in all_data_export.columns:
                short_col_idx = all_data_export.columns.get_loc('short')
                from xlsxwriter.utility import xl_col_to_name
                ws_all.set_column(f"{xl_col_to_name(short_col_idx)}:{xl_col_to_name(short_col_idx)}", 35, short_fmt)
                
            # All_Data 3색 스케일 Conditional Formatting
            l2fc_cols_raw = raw_res['l2fc_columns']
            target_indices = [all_data_export.columns.get_loc(c) for c in l2fc_cols_raw if c in all_data_export.columns]
            if target_indices:
                first_col = xl_col_to_name(target_indices[0])
                last_col = xl_col_to_name(target_indices[-1])
                ws_all.conditional_format(f"{first_col}2:{last_col}{len(all_data_export)+1}", {
                    'type': '3_color_scale',
                    'min_color': '#4575b4',
                    'mid_color': '#ffffff',
                    'max_color': '#d73027'
                })
                
            # --- Sheet 3: Heatmap (Up + Down 통합 색상 분포) ---
            # RAW 랭킹 기반으로 상하위 히트맵용 마커 추출
            df_heat_raw = raw_res['df_ranking']
            if heatmap_mode == "절대값 Top N (상하위 극단치)":
                df_heat_raw['Max_Abs_L2FC'] = df_heat_raw[l2fc_cols_raw].abs().max(axis=1)
                top_var_raw = df_heat_raw.sort_values(by='Max_Abs_L2FC', ascending=False).head(abs_n)
                top_var_raw = top_var_raw.sort_values(by='Mean_L2FC', ascending=False)
            else:
                up_df_raw = df_heat_raw[df_heat_raw['Mean_L2FC'] > 0].sort_values(by='Mean_L2FC', ascending=False).head(up_n)
                down_df_raw = df_heat_raw[df_heat_raw['Mean_L2FC'] < 0].sort_values(by='Mean_L2FC', ascending=True).head(down_n)
                top_var_raw = pd.concat([up_df_raw, down_df_raw])
                top_var_raw = top_var_raw.sort_values(by='Mean_L2FC', ascending=False)
                
            export_cols = []
            if 'Accession' in top_var_raw.columns: export_cols.append('Accession')
            if 'Description' in top_var_raw.columns: export_cols.append('Description')
            export_cols += required_cols + l2fc_cols_raw 
            
            df_heat_export = generate_short_desc(top_var_raw[export_cols].copy())
            df_heat_export.to_excel(writer, sheet_name='Heatmap', index=False)
            ws_heat = writer.sheets['Heatmap']
            if 'short' in df_heat_export.columns:
                s_idx = df_heat_export.columns.get_loc('short')
                ws_heat.set_column(f"{xl_col_to_name(s_idx)}:{xl_col_to_name(s_idx)}", 35, short_fmt)
                
            h_target_indices = [df_heat_export.columns.get_loc(c) for c in l2fc_cols_raw if c in df_heat_export.columns]
            if h_target_indices:
                ws_heat.conditional_format(f"{xl_col_to_name(h_target_indices[0])}2:{xl_col_to_name(h_target_indices[-1])}{len(df_heat_export)+1}", {
                    'type': '3_color_scale',
                    'min_color': '#4575b4',
                    'mid_color': '#ffffff',
                    'max_color': '#d73027'
                })
                
            # --- Sheet 4~: Up / Down 시트 (각 실험군별) ---
            safe_exp_names = [name.replace('~', '-') for name in experimental_groups]
            for idx, safe_exp in enumerate(safe_exp_names):
                exp_c = exp_cols[idx]
                l2fc_col = l2fc_cols_raw[idx]
                fc_ratio_col = f"Ratio ({safe_exp}/{control_group.replace('~', '-')})"
                
                df_sorted = raw_res['df_ranking'].sort_values(by=l2fc_col, ascending=False)
                up_reg_max = df_sorted.head(100).copy()
                down_reg_max = df_sorted.tail(100).sort_values(by=l2fc_col, ascending=True).copy()
                
                disp_cols = []
                if 'Accession' in raw_res['df_complete'].columns: disp_cols.append('Accession')
                if 'Description' in raw_res['df_complete'].columns: disp_cols.append('Description')
                disp_cols += [fc_ratio_col, l2fc_col, exp_c, control_col]
                
                up_parsed = generate_short_desc(up_reg_max[disp_cols])
                down_parsed = generate_short_desc(down_reg_max[disp_cols])
                
                safe_sheet_str = safe_exp[:8].replace('/', '').replace(' ', '_')
                sheet_up = f"Up_{safe_sheet_str}"
                sheet_dn = f"Dw_{safe_sheet_str}"  # Dw로 설정 (시트명 길이 래핑)
                
                up_parsed.to_excel(writer, sheet_name=sheet_up, index=False)
                if 'short' in up_parsed.columns:
                    ws_up = writer.sheets[sheet_up]
                    ws_up.set_column(f"{xl_col_to_name(up_parsed.columns.get_loc('short'))}:{xl_col_to_name(up_parsed.columns.get_loc('short'))}", 35, short_fmt)
                    
                down_parsed.to_excel(writer, sheet_name=sheet_dn, index=False)
                if 'short' in down_parsed.columns:
                    ws_dn = writer.sheets[sheet_dn]
                    ws_dn.set_column(f"{xl_col_to_name(down_parsed.columns.get_loc('short'))}:{xl_col_to_name(down_parsed.columns.get_loc('short'))}", 35, short_fmt)
                    
            # --- Sheet: Keyword (Up/Down 통합 키워드) ---
            kw_combined_parts = []
            if 'Function' in raw_res['df_complete'].columns:
                for idx, safe_exp in enumerate(safe_exp_names):
                    l2fc_col = l2fc_cols_raw[idx]
                    df_sorted = raw_res['df_ranking'].sort_values(by=l2fc_col, ascending=False)
                    
                    final_up_kws = get_go_keywords(df_sorted.head(100)['Function'], extra_stopwords=up_stopwords)
                    final_dn_kws = get_go_keywords(df_sorted.tail(100)['Function'], extra_stopwords=down_stopwords)
                    
                    if final_up_kws:
                        kw_up = pd.DataFrame(final_up_kws.most_common(50), columns=['Keyword', 'Frequency'])
                        kw_up['Direction'] = 'Up-regulated'
                        kw_up['Experiment'] = safe_exp
                        kw_combined_parts.append(kw_up)
                    if final_dn_kws:
                        kw_dn = pd.DataFrame(final_dn_kws.most_common(50), columns=['Keyword', 'Frequency'])
                        kw_dn['Direction'] = 'Down-regulated'
                        kw_dn['Experiment'] = safe_exp
                        kw_combined_parts.append(kw_dn)
                        
            if kw_combined_parts:
                kw_combined_df = pd.concat(kw_combined_parts, ignore_index=True)
                kw_combined_df = kw_combined_df[['Experiment', 'Direction', 'Keyword', 'Frequency']]
                
                # Split KW into KWU (Keywords Up) and KWD (Keywords Down) sheets to be fully compatible with meta-analysis
                kw_u_df = kw_combined_df[kw_combined_df['Direction'] == 'Up-regulated'].copy()
                kw_d_df = kw_combined_df[kw_combined_df['Direction'] == 'Down-regulated'].copy()
                
                if not kw_u_df.empty:
                    kw_u_df.to_excel(writer, sheet_name='KWU_Keywords', index=False)
                if not kw_d_df.empty:
                    kw_d_df.to_excel(writer, sheet_name='KWD_Keywords', index=False)
                    
        return jsonify({
            'success': True,
            'raw': {
                'heatmap_chart': raw_res['heatmap_chart'],
                'search_bar_chart': raw_res['search_bar_chart'],
                'experiments': raw_res['experiments']
            },
            'normalized': {
                'heatmap_chart': norm_res['heatmap_chart'],
                'search_bar_chart': norm_res['search_bar_chart'],
                'experiments': norm_res['experiments'],
                'applied': any_norm_applied
            },
            'excel_download_url': f"/api/download/{export_filename}"
        })
    except Exception as e:
        import traceback
        print(traceback.format_exc())
        return jsonify({'error': f'분석 처리 중 에러 발생: {str(e)}'}), 500

@app.route('/api/meta-analysis', methods=['POST'])
def meta_analysis():
    if 'files' not in request.files:
        return jsonify({'error': '업로드된 파일이 없습니다.'}), 400
        
    uploaded_files = request.files.getlist('files')
    if not uploaded_files or len(uploaded_files) == 0:
        return jsonify({'error': '비교 분석할 파일을 최소 1개 이상 올려주세요.'}), 400
        
    saved_paths = []
    up_dn_counts = []
    top_items_list = []
    rep_up_list = []
    rep_dn_list = []
    kw_list = []
    
    meta_id = str(uuid.uuid4())
    
    try:
        for f in uploaded_files:
            f_id = str(uuid.uuid4())[:8]
            ext = os.path.splitext(f.filename)[1].lower()
            filename = f"meta_{f_id}_{f.filename}"
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            f.save(filepath)
            saved_paths.append(filepath)
            
            f_shortname = f.filename[:12]
            xls = pd.ExcelFile(filepath)
            
            # Up / Down 시트 추출
            u_sheets = [s for s in xls.sheet_names if s.startswith('Up_')]
            d_sheets = [s for s in xls.sheet_names if s.startswith('Dw_')]
            
            for us, ds in zip(u_sheets, d_sheets):
                u_df = pd.read_excel(xls, us)
                d_df = pd.read_excel(xls, ds)
                
                exp_name = us.replace('Up_', '')
                up_dn_counts.append({'File': f_shortname, 'Experiment': exp_name, 'Direction': 'Up-regulated', 'Count': len(u_df)})
                up_dn_counts.append({'File': f_shortname, 'Experiment': exp_name, 'Direction': 'Down-regulated', 'Count': len(d_df)})
                
                # 각 파일별 극단치 Top 5
                short_col = 'short' if 'short' in u_df.columns else (u_df.columns[0] if len(u_df.columns)>0 else None)
                if short_col and len(u_df) > 0:
                    u_top = u_df.head(5).copy()
                    u_top['File_Exp'] = f"{f_shortname}_{exp_name}"
                    top_items_list.append(u_top)
                    rep_up_list.extend(u_df[short_col].tolist())
                    
                if short_col and len(d_df) > 0:
                    d_top = d_df.head(5).copy()
                    d_top['File_Exp'] = f"{f_shortname}_{exp_name}"
                    top_items_list.append(d_top)
                    rep_dn_list.extend(d_df[short_col].tolist())
                    
            # 기능 키워드 병합
            us_kw = [s for s in xls.sheet_names if s.startswith('KWU')]
            ds_kw = [s for s in xls.sheet_names if s.startswith('KWD')]
            for us in us_kw:
                kw = pd.read_excel(xls, us)
                kw['Direction'] = 'Up-regulated'
                kw_list.append(kw)
            for ds in ds_kw:
                kw = pd.read_excel(xls, ds)
                kw['Direction'] = 'Down-regulated'
                kw_list.append(kw)
                
        # --- 결과 집계 및 시각화 준비 ---
        sum_df = pd.DataFrame(up_dn_counts)
        
        # Insight 1: 파일별 전체 변화 (Macro Bar)
        fig1_json = None
        tot_up = 0
        tot_dn = 0
        if not sum_df.empty:
            s_agg = sum_df.groupby(['File', 'Direction'])['Count'].sum().reset_index()
            fig1 = px.bar(s_agg, x='File', y='Count', color='Direction', barmode='group', title="업로드 파일별 전체 Up/Down 단백질 판별 개수 비교", color_discrete_map={'Up-regulated':'crimson','Down-regulated':'royalblue'})
            fig1_json = pio.to_json(fig1)
            tot_up = int(sum_df[sum_df['Direction']=='Up-regulated']['Count'].sum())
            tot_dn = int(sum_df[sum_df['Direction']=='Down-regulated']['Count'].sum())
            
        # Insight 2: 극단치 Top 5 변화
        fig2_json = None
        if top_items_list:
            top_df = pd.concat(top_items_list, ignore_index=True)
            if 'short' in top_df.columns:
                target_fc = [c for c in top_df.columns if c.startswith('Log2FC_')]
                if target_fc:
                    fig2 = px.bar(top_df, x='short', y=target_fc[0], color='File_Exp', title="파일별 Top FC 변화 마커 상세 (short name 래핑)")
                    fig2_json = pio.to_json(fig2)
                    
        # Insight 3: 공통 단골 마커 (2회 이상)
        rep_up_df = pd.DataFrame(Counter(rep_up_list).most_common(), columns=['Gene', 'Occurrences'])
        rep_dn_df = pd.DataFrame(Counter(rep_dn_list).most_common(), columns=['Gene', 'Occurrences'])
        rep_up_df = rep_up_df[rep_up_df['Occurrences'] > 1]
        rep_dn_df = rep_dn_df[rep_dn_df['Occurrences'] > 1]
        
        common_up_table = rep_up_df.head(15).to_dict(orient='records')
        common_dn_table = rep_dn_df.head(15).to_dict(orient='records')
        
        # Insight 4: 기능(GO-Term) 대통합 인사이트
        fig_u_go_json = None
        fig_d_go_json = None
        u_agg_kw = pd.DataFrame()
        d_agg_kw = pd.DataFrame()
        rep_up_top = ""
        rep_dn_top = ""
        
        if kw_list:
            all_kw_df = pd.concat(kw_list)
            kw_agg = all_kw_df.groupby(['Direction', 'Keyword'])['Frequency'].sum().reset_index()
            
            u_agg_kw = kw_agg[kw_agg['Direction'] == 'Up-regulated'].sort_values('Frequency', ascending=False).head(15)
            if not u_agg_kw.empty:
                fig_u = px.bar(u_agg_kw, x='Frequency', y='Keyword', orientation='h', title="통합 빈출 Up-regulated 기능", color='Frequency', color_continuous_scale='Reds')
                fig_u.update_layout(yaxis={'categoryorder':'total ascending'})
                fig_u_go_json = pio.to_json(fig_u)
                rep_up_top = u_agg_kw.iloc[0]['Keyword']
                
            d_agg_kw = kw_agg[kw_agg['Direction'] == 'Down-regulated'].sort_values('Frequency', ascending=False).head(15)
            if not d_agg_kw.empty:
                fig_d = px.bar(d_agg_kw, x='Frequency', y='Keyword', orientation='h', title="통합 빈출 Down-regulated 기능", color='Frequency', color_continuous_scale='Blues')
                fig_d.update_layout(yaxis={'categoryorder':'total ascending'})
                fig_d_go_json = pio.to_json(fig_d)
                rep_dn_top = d_agg_kw.iloc[0]['Keyword']
                
        # Excel 및 PPTX 생성
        excel_out_filename = f"Meta_Insights_Data_{meta_id}.xlsx"
        excel_out_path = os.path.join(app.config['UPLOAD_FOLDER'], excel_out_filename)
        
        with pd.ExcelWriter(excel_out_path, engine='xlsxwriter') as wr:
            if not sum_df.empty: sum_df.to_excel(wr, sheet_name='전체변화량_Summary', index=False)
            if not rep_up_df.empty: rep_up_df.to_excel(wr, sheet_name='공통유전자_Up_Repeated', index=False)
            if not rep_dn_df.empty: rep_dn_df.to_excel(wr, sheet_name='공통유전자_Down_Repeated', index=False)
            if not u_agg_kw.empty: u_agg_kw.to_excel(wr, sheet_name='통합기능_Up_Keywords', index=False)
            if not d_agg_kw.empty: d_agg_kw.to_excel(wr, sheet_name='통합기능_Down_Keywords', index=False)
            
        pptx_out_filename = f"Meta_Analysis_Report_{meta_id}.pptx"
        pptx_out_path = os.path.join(app.config['UPLOAD_FOLDER'], pptx_out_filename)
        ppt_bytes = generate_pptx_report(sum_df, top_items_list, rep_up_df, rep_dn_df, u_agg_kw, d_agg_kw)
        with open(pptx_out_path, 'wb') as f_ppt:
            f_ppt.write(ppt_bytes)
            
        # 임시 업로드 파일들 삭제
        for p in saved_paths:
            if os.path.exists(p):
                os.remove(p)
                
        return jsonify({
            'success': True,
            'chart_macro': fig1_json,
            'chart_extreme': fig2_json,
            'chart_go_up': fig_u_go_json,
            'chart_go_down': fig_d_go_json,
            'common_up_table': common_up_table,
            'common_dn_table': common_dn_table,
            'summary': {
                'total_up': tot_up,
                'total_down': tot_dn,
                'rep_up_top': rep_up_top,
                'rep_dn_top': rep_dn_top
            },
            'excel_download_url': f"/api/download/{excel_out_filename}",
            'pptx_download_url': f"/api/download/{pptx_out_filename}"
        })
    except Exception as e:
        import traceback
        print(traceback.format_exc())
        return jsonify({'error': f'메타 분석 중 에러 발생: {str(e)}'}), 500

@app.route('/api/master-cleanup', methods=['POST'])
def master_cleanup():
    # 직접 파일 업로드 혹은 기본 저장된 파일 선택
    master_file = None
    use_default = request.form.get('use_default') == 'true'
    default_name = request.form.get('default_name')
    
    cleanup_id = str(uuid.uuid4())
    temp_path = os.path.join(app.config['UPLOAD_FOLDER'], f"cleanup_raw_{cleanup_id}")
    
    try:
        if use_default:
            if not default_name:
                default_name = "중국기사용화장품원료_cleanup ver..xlsx"
            if not os.path.exists(default_name):
                return jsonify({'error': '기본 저장된 파일을 찾을 수 없습니다.'}), 400
            file_path = default_name
        else:
            if 'file' not in request.files:
                return jsonify({'error': '업로드할 원료 파일이 없습니다.'}), 400
            uploaded_file = request.files['file']
            ext = os.path.splitext(uploaded_file.filename)[1].lower()
            file_path = temp_path + ext
            uploaded_file.save(file_path)
            
        # 데이터 파싱
        df, inci_col = load_cosmetic_master(file_path)
        
        # 순번 확인/생성
        seq_col = None
        for c in df.columns:
            if '순번' in str(c) or c == '#':
                seq_col = c
                break
        if seq_col is None:
            df.insert(0, '순번', range(1, len(df) + 1))
            seq_col = '순번'
            
        # 원료기준명 설정
        if inci_col:
            df['원료기준명'] = df[inci_col]
        else:
            df['원료기준명'] = ''
            
        # 분류 추정
        df['원료분류추정'] = df['원료기준명'].apply(classify_ingredient)
        df['기사용여부'] = 'Y'
        df['근거'] = '중국기사용화장품원료목록(2021년판) 등재'
        
        needs_review = df['정규화명'].apply(lambda x: len(x) < 3 if x else True)
        df['수동검토필요'] = needs_review.map({True: 'Y', False: 'N'})
        
        if '비고' not in df.columns:
            df['비고'] = ''
            
        # 중문명 제거
        drop_zh = [c for c in df.columns if '중문' in str(c)]
        df = df.drop(columns=drop_zh, errors='ignore')
        
        # 출력 컬럼 구성
        out_cols = [seq_col]
        if inci_col and inci_col in df.columns:
            out_cols.append(inci_col)
        out_cols += ['원료기준명', '정규화명', '원료분류추정', '기사용여부', '근거', '수동검토필요', '비고']
        out_cols = [c for c in out_cols if c in df.columns]
        df_out = df[out_cols]
        
        # 분류 통계
        cls_counts = df_out['원료분류추정'].value_counts()
        cls_summary = cls_counts.reset_index().rename(columns={'index': 'category', 'count': 'count'}).to_dict(orient='records')
        
        # Pie 차트 생성
        fig_pie = px.pie(values=cls_counts.values, names=cls_counts.index, title="원료 분류 비율")
        fig_pie_json = pio.to_json(fig_pie)
        
        # 미리보기 50행
        preview_data = df_out.head(50).fillna('').to_dict(orient='records')
        
        # 파일 저장
        export_filename = f"01_master_cleanup_{cleanup_id}.xlsx"
        export_path = os.path.join(app.config['UPLOAD_FOLDER'], export_filename)
        with pd.ExcelWriter(export_path, engine='openpyxl') as writer:
            df_out.to_excel(writer, sheet_name='Master', index=False)
            
        # 업로드한 임시 raw 파일 제거
        if not use_default and os.path.exists(file_path):
            os.remove(file_path)
            
        return jsonify({
            'success': True,
            'total_rows': len(df_out),
            'classification_summary': cls_summary,
            'chart_pie': fig_pie_json,
            'preview_columns': df_out.columns.tolist(),
            'preview_data': preview_data,
            'excel_download_url': f"/api/download/{export_filename}"
        })
    except Exception as e:
        import traceback
        print(traceback.format_exc())
        return jsonify({'error': f'원료 마스터 정리 처리 실패: {str(e)}'}), 500

@app.route('/api/keyword-extraction', methods=['POST'])
def keyword_extraction():
    if 'file' not in request.files:
        return jsonify({'error': '업로드된 파일이 없습니다.'}), 400
        
    uploaded_file = request.files['file']
    ext = os.path.splitext(uploaded_file.filename)[1].lower()
    
    cleanup_id = str(uuid.uuid4())
    temp_path = os.path.join(app.config['UPLOAD_FOLDER'], f"kw_extract_raw_{cleanup_id}{ext}")
    uploaded_file.save(temp_path)
    
    try:
        xls = pd.ExcelFile(temp_path)
        sheet_name = 'All_Data' if 'All_Data' in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=sheet_name)
        
        if 'Description' not in df.columns:
            return jsonify({'error': "XLSX 파일 내에 'Description' 컬럼이 존재하지 않습니다. 단일 정밀 분석의 엑셀 결과 파일을 업로드하세요."}), 400
            
        # short 컬럼 없으면 생성
        if 'short' not in df.columns:
            df['short'] = df['Description'].apply(
                lambda x: str(x).split(' OS=')[0].split(' OX=')[0].strip() if pd.notna(x) else ''
            )
            
        df['Base_Name'] = df.apply(extract_base_name, axis=1)
        df['Simplified_Name'] = df['Base_Name'].apply(simplify_protein_name)
        df['일반화키워드'] = df['Simplified_Name'].apply(normalize_text)
        df['Candidate_Cosmetic_Name'] = df.apply(build_derivative_candidates, axis=1)
        df['정규화_Base_Name'] = df['Base_Name'].apply(normalize_text)
        df['정규화_Simplified_Name'] = df['Simplified_Name'].apply(normalize_text)
        df['키워드추출근거'] = df.apply(
            lambda r: 'short 컬럼 사용' if (pd.notna(r.get('short')) and str(r.get('short', '')).strip()) else 'Description에서 추출',
            axis=1
        )
        
        out_cols = ['Accession', 'Description', 'short']
        if 'Function' in df.columns:
            out_cols.append('Function')
        out_cols += ['Base_Name', 'Simplified_Name', '일반화키워드', 'Candidate_Cosmetic_Name', '정규화_Base_Name', '정규화_Simplified_Name', '키워드추출근거']
        out_cols = [c for c in out_cols if c in df.columns]
        df_out = df[out_cols]
        
        # 화장품 후보명 빈도 계산 및 Bar Chart
        all_cands = []
        for c in df_out['Candidate_Cosmetic_Name'].dropna():
            all_cands.extend([x.strip() for x in str(c).split('|') if x.strip()])
            
        fig_cands_json = None
        if all_cands:
            cand_counts = Counter(all_cands).most_common(20)
            cand_df = pd.DataFrame(cand_counts, columns=['후보명', '빈도'])
            fig_bar = px.bar(cand_df, x='빈도', y='후보명', orientation='h', color='빈도', color_continuous_scale='Viridis', title="화장품 후보명 빈출 Top 20")
            fig_bar.update_layout(yaxis={'categoryorder': 'total ascending'})
            fig_cands_json = pio.to_json(fig_bar)
            
        # 엑셀 파일 저장
        new_kw_cols = ['Base_Name', 'Simplified_Name', '일반화키워드', 'Candidate_Cosmetic_Name', '정규화_Base_Name', '정규화_Simplified_Name', '키워드추출근거']
        new_kw_cols = [c for c in new_kw_cols if c in df.columns]
        orig_cols = [c for c in df.columns if c not in new_kw_cols]
        df_merged = df[orig_cols + new_kw_cols].copy()
        
        export_filename = f"02_keyword_extraction_{cleanup_id}.xlsx"
        export_path = os.path.join(app.config['UPLOAD_FOLDER'], export_filename)
        
        with pd.ExcelWriter(export_path, engine='xlsxwriter') as writer:
            workbook = writer.book
            
            # Sheet 1: Keywords
            df_out.to_excel(writer, sheet_name='Keywords', index=False)
            
            # Sheet 2: 원본+키워드 (컬럼 추가 및 conditional format 적용)
            df_merged.to_excel(writer, sheet_name='원본+키워드', index=False)
            ws_merged = writer.sheets['원본+키워드']
            
            l2fc_indices = [df_merged.columns.get_loc(c) for c in df_merged.columns if c.startswith('Log2FC')]
            if l2fc_indices:
                from xlsxwriter.utility import xl_col_to_name
                first_col = xl_col_to_name(l2fc_indices[0])
                last_col = xl_col_to_name(l2fc_indices[-1])
                ws_merged.conditional_format(f"{first_col}2:{last_col}{len(df_merged)+1}", {
                    'type': '3_color_scale',
                    'min_color': '#4575b4',
                    'mid_color': '#ffffff',
                    'max_color': '#d73027'
                })
                
            # 키워드 추가 컬럼 연노랑 배경 지정
            kw_fmt = workbook.add_format({'bg_color': '#FFFACD'})
            for kc in new_kw_cols:
                if kc in df_merged.columns:
                    col_idx = df_merged.columns.get_loc(kc)
                    col_letter = xl_col_to_name(col_idx)
                    ws_merged.set_column(f"{col_letter}:{col_letter}", 30, kw_fmt)
                    
        # 임시 raw 파일 제거
        if os.path.exists(temp_path):
            os.remove(temp_path)
            
        return jsonify({
            'success': True,
            'total_rows': len(df_out),
            'chart_candidates': fig_cands_json,
            'preview_columns': df_out.columns.tolist(),
            'preview_data': df_out.head(50).fillna('').to_dict(orient='records'),
            'excel_download_url': f"/api/download/{export_filename}"
        })
    except Exception as e:
        import traceback
        print(traceback.format_exc())
        return jsonify({'error': f'키워드 추출 중 에러 발생: {str(e)}'}), 500

@app.route('/api/second-match', methods=['POST'])
def second_match():
    # 기사용 원료 파일 및 키워드 추출 파일
    use_default = request.form.get('use_default') == 'true'
    default_name = request.form.get('default_name')
    selected_kw_sheet = request.form.get('kw_sheet_select')
    
    match_id = str(uuid.uuid4())
    temp_master = os.path.join(app.config['UPLOAD_FOLDER'], f"match_master_{match_id}")
    temp_kw = os.path.join(app.config['UPLOAD_FOLDER'], f"match_kw_{match_id}.xlsx")
    
    try:
        # 1. 기사용 원료 파일 획득
        if use_default:
            if not default_name:
                default_name = "중국기사용화장품원료_cleanup ver..xlsx"
            if not os.path.exists(default_name):
                return jsonify({'error': '기본 저장된 마스터 파일을 찾을 수 없습니다.'}), 400
            master_path = default_name
        else:
            if 'master_file' not in request.files:
                return jsonify({'error': '마스터 파일을 찾을 수 없습니다.'}), 400
            m_file = request.files['master_file']
            m_ext = os.path.splitext(m_file.filename)[1].lower()
            master_path = temp_master + m_ext
            m_file.save(master_path)
            
        # 2. 키워드 추출 결과 파일 획득
        if 'kw_file' not in request.files:
            return jsonify({'error': '키워드 결과 파일을 찾을 수 없습니다.'}), 400
        k_file = request.files['kw_file']
        k_file.save(temp_kw)
        
        # 3. 매칭 수행
        master_df, inci_col = load_cosmetic_master(master_path)
        
        xls = pd.ExcelFile(temp_kw)
        if not selected_kw_sheet:
            selected_kw_sheet = xls.sheet_names[0]
        kw_df = pd.read_excel(xls, sheet_name=selected_kw_sheet)
        
        orig_l2fc_cols = [c for c in kw_df.columns if c.startswith('Log2FC')]
        
        # 2차 매칭 코어 실행
        result_df = run_second_match(kw_df, master_df, inci_col)
        
        # 통계 산출
        type_counts = result_df['Match_Type'].value_counts()
        type_summary = type_counts.to_dict()
        
        matched_count = len(result_df[result_df['Match_Type'] != 'no_match'])
        total_count = len(result_df)
        match_rate = (matched_count / total_count * 100) if total_count > 0 else 0
        
        # 4. 결과 통합 엑셀 저장
        export_match_cols = ['Match_Type', 'Usable_Flag', 'Comment']
        df_main = kw_df.copy()
        if '키워드추출근거' in df_main.columns:
            df_main = df_main.drop(columns=['키워드추출근거'])
        for mc in export_match_cols:
            if mc in result_df.columns:
                df_main[mc] = result_df[mc].values
                
        if 'Match_Type' in df_main.columns:
            df_main['Match_Type'] = df_main['Match_Type'].replace('no_match', '-')
            
        summary_cols = []
        if 'Accession' in df_main.columns: summary_cols.append('Accession')
        if 'short' in df_main.columns: summary_cols.append('short')
        summary_cols += orig_l2fc_cols
        summary_cols += [mc for mc in export_match_cols if mc in df_main.columns]
        
        df_summary_matched = df_main[df_main['Match_Type'] != '-'][summary_cols].copy() if 'Match_Type' in df_main.columns else pd.DataFrame()
        
        match_type_desc = {
            '-': '기사용리스트 매칭되는 단어 없음',
            'derivative_candidate_match': '기사용리스트 일부에 매칭되는 단어 존재',
            'broad_contains_match': '단어의 일부가 기사용리스트 매칭',
            'exact_simplified_match': '기사용리스트에 정확히 매칭',
            'exact_base_match': '기사용리스트에 정확히 매칭 (Base Name)',
        }
        type_summary_df = type_counts.reset_index()
        type_summary_df.columns = ['Match_Type', 'Count']
        type_summary_df['설명'] = type_summary_df['Match_Type'].map(match_type_desc).fillna('')
        
        export_filename = f"03_match_result_{match_id}.xlsx"
        export_path = os.path.join(app.config['UPLOAD_FOLDER'], export_filename)
        
        with pd.ExcelWriter(export_path, engine='xlsxwriter') as writer:
            workbook = writer.book
            from xlsxwriter.utility import xl_col_to_name
            
            def apply_usable_flag_fmt(ws, df_target):
                if 'Usable_Flag' not in df_target.columns:
                    return
                ui = df_target.columns.get_loc('Usable_Flag')
                ul = xl_col_to_name(ui)
                ws.conditional_format(f"{ul}2:{ul}{len(df_target)+1}", {
                    'type': 'text', 'criteria': 'containing', 'value': 'Y',
                    'format': workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})
                })
                ws.conditional_format(f"{ul}2:{ul}{len(df_target)+1}", {
                    'type': 'cell', 'criteria': '==', 'value': '"N"',
                    'format': workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
                })
                
            def apply_l2fc_color(ws, df_target, l2fc_cols):
                l2fc_idxs = [df_target.columns.get_loc(c) for c in l2fc_cols if c in df_target.columns]
                if l2fc_idxs:
                    fc = xl_col_to_name(l2fc_idxs[0])
                    lc = xl_col_to_name(l2fc_idxs[-1])
                    ws.conditional_format(f"{fc}2:{lc}{len(df_target)+1}", {
                        'type': '3_color_scale',
                        'min_color': '#4575b4',
                        'mid_color': '#ffffff',
                        'max_color': '#d73027'
                    })
            
            # Sheet 1: MatchResult
            df_main.to_excel(writer, sheet_name='MatchResult', index=False)
            ws_main = writer.sheets['MatchResult']
            apply_usable_flag_fmt(ws_main, df_main)
            if orig_l2fc_cols:
                apply_l2fc_color(ws_main, df_main, orig_l2fc_cols)
            if 'short' in df_main.columns:
                ws_main.set_column(df_main.columns.get_loc('short'), df_main.columns.get_loc('short'), 40)
                
            # Sheet 2: TypeSummary
            type_summary_df.to_excel(writer, sheet_name='TypeSummary', index=False)
            ws_ts = writer.sheets['TypeSummary']
            ws_ts.set_column('A:A', 30)
            ws_ts.set_column('B:B', 10)
            ws_ts.set_column('C:C', 45)
            
            # Sheet 3: MatchSummary
            if not df_summary_matched.empty:
                df_summary_matched.to_excel(writer, sheet_name='MatchSummary', index=False)
                ws_matched = writer.sheets['MatchSummary']
                apply_usable_flag_fmt(ws_matched, df_summary_matched)
                if orig_l2fc_cols:
                    apply_l2fc_color(ws_matched, df_summary_matched, orig_l2fc_cols)
                if 'short' in df_summary_matched.columns:
                    ws_matched.set_column(df_summary_matched.columns.get_loc('short'), df_summary_matched.columns.get_loc('short'), 40)
                    
        # 임시 업로드 파일들 삭제
        if not use_default and os.path.exists(master_path):
            os.remove(master_path)
        if os.path.exists(temp_kw):
            os.remove(temp_kw)
            
        return jsonify({
            'success': True,
            'match_rate': round(match_rate, 2),
            'matched_count': matched_count,
            'total_count': total_count,
            'type_summary': type_summary,
            'preview_columns': result_df.columns.tolist(),
            'preview_data': result_df.head(100).fillna('').to_dict(orient='records'),
            'excel_download_url': f"/api/download/{export_filename}"
        })
    except Exception as e:
        import traceback
        print(traceback.format_exc())
        return jsonify({'error': f'2차 매칭 수행 중 에러 발생: {str(e)}'}), 500

@app.route('/api/download/<filename>')
def download_api_file(filename):
    # uploads 디렉토리 내부에서 파일 검색
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    if not os.path.exists(file_path):
        return jsonify({'error': '요청한 파일을 찾을 수 없거나 만료되었습니다.'}), 404
        
    return send_file(file_path, as_attachment=True, download_name=filename)

# Flask 로컬 구동용 메인 함수
if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8080))
    app.run(host='0.0.0.0', port=port, debug=False)

