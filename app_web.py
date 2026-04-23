import streamlit as st
import pandas as pd
import io
import zipfile

st.set_page_config(page_title="엑셀 시트 분리 도구", page_icon="📊")

st.title("📂 엑셀 시트 분리 마법사")
st.write("엑셀 파일을 업로드하면 각 시트를 개별 파일로 분리해 ZIP으로 묶어드립니다.")

# 1. 파일 업로드 받기
uploaded_file = st.file_uploader("엑셀 파일을 선택하세요", type=["xlsx", "xls"])

if uploaded_file is not None:
    try:
        # 엑셀 읽기
        xls = pd.ExcelFile(uploaded_file)
        sheet_names = xls.sheet_names
        
        st.success(f"총 {len(sheet_names)}개의 시트를 찾았습니다: {', '.join(sheet_names)}")

        # 2. 파일 분리 작업 (메모리 안에서 진행)
        zip_buffer = io.BytesIO()
        
        with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED) as zip_file:
            for name in sheet_names:
                df = pd.read_excel(uploaded_file, sheet_name=name)
                
                # 각 시트를 엑셀 파일로 변환하여 메모리에 저장
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    df.to_excel(writer, index=False)
                
                # ZIP 압축 파일 안에 추가
                zip_file.writestr(f"{name}.xlsx", output.getvalue())

        # 3. 다운로드 버튼 생성
        st.divider()
        st.download_button(
            label="🎁 분리된 파일들(ZIP) 내려받기",
            data=zip_buffer.getvalue(),
            file_name=f"split_{uploaded_file.name.split('.')[0]}.zip",
            mime="application/zip"
        )

    except Exception as e:
        st.error(f"오류가 발생했습니다: {e}")