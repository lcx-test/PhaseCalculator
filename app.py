import streamlit as st
import pandas as pd
import re

# ================= 1. 完整元素周期表（常见1-92号元素原子量） =================
ATOMIC_WEIGHTS = {
    'H': 1.008, 'He': 4.0026, 'Li': 6.94, 'Be': 9.0122, 'B': 10.81, 'C': 12.011, 
    'N': 14.007, 'O': 15.999, 'F': 18.998, 'Ne': 20.180, 'Na': 22.990, 'Mg': 24.305,
    'Al': 26.982, 'Si': 28.085, 'P': 30.974, 'S': 32.06, 'Cl': 35.45, 'Ar': 39.948,
    'K': 39.098, 'Ca': 40.078, 'Sc': 44.956, 'Ti': 47.867, 'V': 50.942, 'Cr': 51.996,
    'Mn': 54.938, 'Fe': 55.845, 'Co': 58.933, 'Ni': 58.693, 'Cu': 63.546, 'Zn': 65.38,
    'Ga': 69.723, 'Ge': 72.630, 'As': 74.922, 'Se': 78.971, 'Br': 79.904, 'Kr': 83.798,
    'Rb': 85.468, 'Sr': 87.62, 'Y': 88.906, 'Zr': 91.224, 'Nb': 92.906, 'Mo': 95.95,
    'Tc': 98, 'Ru': 101.07, 'Rh': 102.91, 'Pd': 106.42, 'Ag': 107.87, 'Cd': 112.41,
    'In': 114.82, 'Sn': 118.71, 'Sb': 121.76, 'Te': 127.60, 'I': 126.90, 'Xe': 131.29,
    'Cs': 132.91, 'Ba': 137.33, 'La': 138.91, 'Ce': 140.12, 'Pr': 140.91, 'Nd': 144.24,
    'Pm': 145, 'Sm': 150.36, 'Eu': 151.96, 'Gd': 157.25, 'Tb': 158.93, 'Dy': 162.50,
    'Ho': 164.93, 'Er': 167.26, 'Tm': 168.93, 'Yb': 173.05, 'Lu': 174.97, 'Hf': 178.49,
    'Ta': 180.95, 'W': 183.84, 'Re': 186.21, 'Os': 190.23, 'Ir': 192.22, 'Pt': 195.08,
    'Au': 196.97, 'Hg': 200.59, 'Tl': 204.38, 'Pb': 207.2, 'Bi': 208.98, 'Th': 232.04,
    'U': 238.03
}

DEFAULT_OXIDES = {
    'Al': 'Al2O3', 'Fe': 'Fe2O3', 'Mg': 'MgO', 'Ca': 'CaO', 'Si': 'SiO2',
    'Ti': 'TiO2', 'K': 'K2O', 'Na': 'Na2O', 'H': 'H2O', 'C': 'CO2',
    'Mn': 'MnO', 'P': 'P2O5', 'S': 'SO3', 'Cu': 'CuO', 'Sr': 'SrO',
    'Cl': 'Cl', 'Co': 'CoO', 'Cr': 'Cr2O3', 'Ni': 'NiO', 'Zn': 'ZnO', 
    'Zr': 'ZrO2', 'Ba': 'BaO', 'Pb': 'PbO', 'Sn': 'SnO2'
}

# ================= 2. 终极纠错解析引擎 =================
def parse_formula(formula):
    formula = str(formula).replace(' ', '')
    # 把易混淆字符替换：将数字 1 替换为字母 l（针对 A1 -> Al）
    formula = re.sub(r'([A-Z])1', r'\1l', formula)
    # 小写 o 换成大写 O
    formula = formula.replace('o', 'O')
    
    parsed_elements = {}
    
    # 展开括号
    while '(' in formula:
        match = re.search(r'\(([^()]+)\)(\d*\.?\d*)', formula)
        if not match:
            break
        inner_content, multiplier = match.groups()
        multiplier = float(multiplier) if multiplier else 1.0
        
        temp_parsed = parse_simple_string(inner_content)
        for el, num in temp_parsed.items():
            parsed_elements[el] = parsed_elements.get(el, 0) + num * multiplier
            
        formula = formula[:match.start()] + formula[match.end():] 
    
    simple_parsed = parse_simple_string(formula)
    for el, num in simple_parsed.items():
        parsed_elements[el] = parsed_elements.get(el, 0) + num
        
    return parsed_elements

def parse_simple_string(text):
    elements = {}
    pattern = r'([A-Z][a-z]*)(\d*\.?\d*)'
    matches = re.findall(pattern, text)
    
    for el, num in matches:
        n = float(num) if num else 1.0
        # 强制比对元素周期表
        if el in ATOMIC_WEIGHTS:
            elements[el] = elements.get(el, 0) + n
        else:
            corrected_el = el[0].upper() + el[1:].lower()
            if corrected_el in ATOMIC_WEIGHTS:
                elements[corrected_el] = elements.get(corrected_el, 0) + n
            elif el[0] in ATOMIC_WEIGHTS and len(el) > 1:
                # 处理 AL 没被拆开的情况，强制拆成 Al
                if el[1] == 'l':
                     elements['Al'] = elements.get('Al', 0) + n
    return elements

def calc_molar_mass(comp_dict):
    return sum(ATOMIC_WEIGHTS.get(el, 0) * num for el, num in comp_dict.items())

# ================= 3. 网页界面设计 =================
st.set_page_config(page_title="物相氧化物折算工具", layout="wide")
st.title("🧪 物相定量分析 -> 氧化物重量百分比折算")

st.markdown("""
**使用说明：**
1. 上传 Excel（必须包含 `物相` 和 `物相占比` 两列）。
2. 在下方 **勾选你需要折算的元素**，不需要折算或识别错误的元素请**取消勾选**。
3. 修改目标分子式（比如单质Al想保留为Al，就不改）。
4. 点击计算，未勾选的元素将被忽略，勾选的元素折算后重新归一化到 100%。
""")

uploaded_file = st.file_uploader("📂 请上传 Excel 文件", type=["xlsx", "csv"])

if uploaded_file is not None:
    if uploaded_file.name.endswith('.csv'):
        df_input = pd.read_csv(uploaded_file)
    else:
        df_input = pd.read_excel(uploaded_file, engine="openpyxl")
    
    df_input = df_input.dropna(subset=['物相', '物相占比'])
    
    all_elements = set()
    for phase in df_input['物相']:
        try:
            comp = parse_formula(str(phase))
            all_elements.update(comp.keys())
        except:
            pass
            
    all_elements.discard('O') 
    
    st.subheader("🔧 步骤一：选取需要折算的元素并设定目标分子式")
    st.info("如果发现下面出现了你表格中不存在的元素（如误识别），请直接取消勾选它。修改分子式后请按回车键确认。")
    
    user_oxide_map = {}
    selected_elements = []
    
    sorted_elements = sorted(all_elements)
    cols = st.columns(3) 
    
    for i, el in enumerate(sorted_elements):
        default_target = DEFAULT_OXIDES.get(el, el) 
        with cols[i % 3]:
            is_selected = st.checkbox(f"折算 {el} 元素", value=True, key=f"check_{el}")
            
            if is_selected:
                target = st.text_input(f"-> {el} 的目标分子式：", value=default_target, key=f"text_{el}")
                user_oxide_map[el] = target
                selected_elements.append(el)
            else:
                st.caption("（该元素不参与折算）")

    st.markdown("---")
    
    if st.button("🚀 步骤二：开始计算", type="primary"):
        if len(selected_elements) == 0:
            st.error("你至少需要勾选一个元素才能计算哦！")
        else:
            results = []
            
            for index, row in df_input.iterrows():
                phase = str(row['物相'])
                wt = float(row['物相占比'])
                
                try:
                    phase_comp = parse_formula(phase)
                except:
                    st.error(f"化学式 {phase} 解析失败。")
                    continue
                    
                phase_mass = 0
                for el, count in phase_comp.items():
                    if el in ATOMIC_WEIGHTS:
                         phase_mass += ATOMIC_WEIGHTS[el] * count
                
                if phase_mass == 0: continue
                
                result_row = {"物相": phase, "物相占比%": wt, "摩尔质量": round(phase_mass, 2)}
                
                for el, count in phase_comp.items():
                    if el == 'O': continue 
                    
                    if el in selected_elements and el in user_oxide_map:
                        target_ox = user_oxide_map[el].strip()
                        if not target_ox: continue
                        
                        result_row[f"原子数_{el}"] = count
                        
                        try:
                            ox_comp = parse_formula(target_ox)
                            ox_mass = calc_molar_mass(ox_comp)
                            el_in_ox = ox_comp.get(el, 0)
                        except:
                            st.error(f"目标分子式 {target_ox} 解析失败。")
                            continue
                            
                        if el_in_ox > 0:
                            mass_contribution = (wt / phase_mass) * ox_mass * (count / el_in_ox)
                            result_row[f"折算_{target_ox}"] = mass_contribution
                
                results.append(result_row)
                
            df_result = pd.DataFrame(results).fillna(0)
            ox_columns = [c for c in df_result.columns if c.startswith('折算_')]
            
            if len(ox_columns) == 0:
                st.warning("没有计算出任何氧化物，请检查输入。")
            else:
                ox_totals = df_result[ox_columns].sum()
                unnormalized_total = ox_totals.sum()
                normalized = (ox_totals / unnormalized_total * 100).round(2)
                
                st.subheader("📊 计算结果")
                
                with st.expander("查看各物相折算明细（未勾选的元素已被剔除）"):
                    st.dataframe(df_result)
                    
                st.success(f"各氧化物重量百分比（仅针对勾选元素；归一化前总和：{round(unnormalized_total, 2)}）")
                
                final_df = pd.DataFrame({
                    "目标氧化物/分子式": [c.replace('折算_', '') for c in ox_columns],
                    "折算质量（合计）": ox_totals.values.round(2),
                    "重量百分比 (%)": normalized.values
                })
                
                st.table(final_df)
                
                csv = final_df.to_csv(index=False).encode('utf-8-sig')
                st.download_button(
                    label="📥 导出最终结果 (CSV)",
                    data=csv,
                    file_name='oxide_results.csv',
                    mime='text/csv',
                )
else:
    st.warning("👆 请先上传 Excel 文件哦！")