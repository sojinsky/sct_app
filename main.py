import streamlit as st
import pandas as pd
from io import BytesIO
from openpyxl.styles import Alignment

# --- 1. 기본 설정 ---
st.set_page_config(page_title="SCT 자동 분류 프로그램", layout="wide")
st.title("📝 SCT 문장완성검사 자동 분류기")
st.success("✅ 프로그램이 정상적으로 실행 중입니다.")
st.markdown("수검자의 응답을 분류하여 **깔끔하게 정리된 엑셀 파일(셀 병합 + 너비 자동조절)**로 저장합니다.")

# --- 2. 데이터: 50개 문항 ---
questions = {
    1: "나에게 이상한 일이 생겼을 때",
    2: "내 생각에 가끔 아버지는",
    3: "우리 윗사람들은",
    4: "나의 장래는",
    5: "어리석게도 내가 두려워하는 것은",
    6: "내 생각에 참다운 친구는",
    7: "내가 어렸을 때는",
    8: "남자에 대해서 무엇보다 좋지 않게 생각하는 것은",
    9: "내가 바라는 여인상(女人像)은",
    10: "남녀가 같이 있는 것을 볼 때",
    11: "내가 늘 원하기는",
    12: "다른 가정과 비교해서 우리 집안은",
    13: "나의 어머니는",
    14: "무슨 일을 해서라도 잊고 싶은 것은",
    15: "내가 믿고 있는 내 능력은",
    16: "내가 정말 행복할 수 있으려면",
    17: "어렸을 때 잘못했다고 느끼는 것은",
    18: "내가 보는 나의 앞날은",
    19: "대개 아버지들이란",
    20: "내 생각에 남자들이란",
    21: "다른 친구들이 모르는 나만의 두려움은",
    22: "내가 싫어하는 사람은",
    23: "결혼 생활에 대한 나의 생각은",
    24: "우리 가족이 나에 대해서",
    25: "내 생각에 여자들이란",
    26: "어머니와 나는",
    27: "내가 저지른 가장 큰 잘못은",
    28: "언젠가 나는",
    29: "내가 바라기에 아버지는",
    30: "나의 야망은",
    31: "윗사람이 오는 것을 보면 나는",
    32: "내가 제일 좋아하는 사람은",
    33: "내가 다시 젊어진다면",
    34: "나의 가장 큰 결점은",
    35: "내가 아는 대부분의 집안은",
    36: "완전한 남성상(男性像)은",
    37: "내가 성교를 했다면",
    38: "행운이 나를 외면했을 때",
    39: "대개 어머니들이란",
    40: "내가 잊고 싶은 두려움은",
    41: "내가 평생 가장 하고 싶은 일은",
    42: "내가 늙으면",
    43: "때때로 두려운 생각이 나를 휩쌀 때",
    44: "내가 없을 때 친구들은",
    45: "생생한 어린 시절의 기억은",
    46: "무엇보다도 좋지 않게 여기는 것은",
    47: "나의 성 생활은",
    48: "내가 어렸을 때 우리 가족은",
    49: "나는 어머니를 좋아했지만",
    50: "아버지와 나는"
}

# --- 3. 로직: 분류 매핑 규칙 ---
categories = {
    "① 어머니에 대한 태도": [13, 26, 39, 49],
    "② 아버지에 대한 태도": [2, 19, 29, 50],
    "③ 가족에 대한 태도": [12, 24, 35, 48],
    "④ 여성에 대한 태도": [9, 25],
    "⑤ 남성에 대한 태도": [8, 20, 36],
    "⑥ 이성, 결혼에 대한 태도": [10, 23, 37, 47],
    "⑦ 친구나 친지에 대한 태도": [6, 22, 32, 44],
    "⑧ 권위자에 대한 태도": [3, 31],
    "⑨ 두려움에 대한 태도": [5, 21, 40, 43],
    "⑩ 죄책감에 대한 태도": [14, 17, 27, 46],
    "⑪ 자신의 능력에 대한 태도": [1, 15, 34, 38],
    "⑫ 과거에 대한 태도": [7, 33, 45],
    "⑬ 미래에 대한 태도": [4, 11, 16, 18, 28],
    "⑭ 목표에 대한 태도": [30, 41, 42]
}

# --- 4. 화면 구성: 입력 폼 ---
st.subheader("1. 문항 입력")
with st.expander("📝 문항 입력 열기/닫기 (여기를 눌러주세요)", expanded=True):
    with st.form("sct_form"):
        answers = {}
        for i in range(1, 51):
            label_text = f"{i}. {questions[i]}"
            answers[i] = st.text_input(label_text, key=f"q{i}")
        
        submitted = st.form_submit_button("📊 결과 분류 및 엑셀 생성")

# --- 5. 결과 처리 및 엑셀 변환 ---
if submitted:
    st.divider()
    st.subheader("2. 분류 결과 확인")
    
    excel_data = []

    for cat_name, q_nums in categories.items():
        with st.container():
            st.markdown(f"### {cat_name}")
            for q_num in q_nums:
                q_text = questions[q_num]
                user_input = answers[q_num] if answers[q_num] else ""
                
                # 화면 표시
                display_text = f"{q_num}. {q_text}"
                st.write(f"**{display_text}**")
                st.info(f"👉 {user_input}")
                
                # 엑셀 데이터 추가
                excel_data.append({
                    "구분": cat_name,
                    "번호": q_num,
                    "제시 문구": q_text,
                    "작성 내용": user_input,
                    "평점": ""
                })

    # --- 6. 엑셀 파일 생성 (병합 + 너비조절) ---
    st.divider()
    st.subheader("3. 결과 저장")
    
    df = pd.DataFrame(excel_data)
    output = BytesIO()
    
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='SCT_결과')
        workbook = writer.book
        worksheet = writer.sheets['SCT_결과']
        
        # 6-1. 셀 병합 및 정렬
        current_row = 2
        for cat_name, q_nums in categories.items():
            count = len(q_nums)
            start = current_row
            end = current_row + count - 1
            
            if count > 1:
                worksheet.merge_cells(start_row=start, start_column=1, end_row=end, end_column=1)
            
            cell = worksheet.cell(row=start, column=1)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            current_row += count

        # 6-2. 열 너비 자동 맞춤 (Auto-fit)
        for column_cells in worksheet.columns:
            length = 0
            col_idx = column_cells[0].column_letter # A, B, C...
            
            for cell in column_cells:
                try:
                    # 셀 내용의 길이를 측정 (한글은 2배로 계산되는 게 아니라서 넉넉하게 잡아야 함)
                    if cell.value:
                        cell_len = len(str(cell.value))
                        if cell_len > length:
                            length = cell_len
                except:
                    pass
            
            # 기본 길이 + 여유분 (한글 깨짐 방지 위해 1.5배 + 2)
            adjusted_width = (length + 2) * 1.5
            worksheet.column_dimensions[col_idx].width = adjusted_width
    
    st.download_button(
        label="📥 엑셀(Excel) 파일 다운로드 (셀 병합 + 자동 너비)",
        data=output.getvalue(),
        file_name="SCT_분류결과.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
with st.sidebar:
    st.header("💁‍♀️ 제작자 정보")
    st.markdown("이 프로그램은 **[위소진]**님이")
    st.markdown("직접 제작한 자동 분류 도구입니다.")
    st.info("문의: a1231237@naver.com") # 이메일 주소나 블로그 링크
