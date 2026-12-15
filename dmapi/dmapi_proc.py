import sys
import os
sys.path.append(os.path.dirname(os.path.abspath(os.path.dirname(__file__))))

from io import BytesIO
import pandas as pd
import base64
import json
import msoffcrypto

def to_excel(r_data):
    try:
        data = json.loads(r_data)
        data_list = data.get("data", [])
        column_mapping = data.get("columns", {})
        password = data.get("pwd")

        df = pd.DataFrame(data_list)
        if column_mapping:
            df = df[list(column_mapping.keys())]  # 컬럼 순서 맞추기
            df = df.rename(columns=column_mapping)

        output = BytesIO()
        # ExcelWriter 한번만 사용
        with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
            df.to_excel(writer, index=False)

        output.seek(0)

        # 비밀번호가 있을 경우 암호화 처리
        if password:
            encrypted_output = BytesIO()
            office_file = msoffcrypto.OfficeFile(output)
            office_file.encrypt(str(password), encrypted_output)
            encrypted_output.seek(0)
            file_bytes = encrypted_output.read()
        else:
            file_bytes = output.read()

        excel_base64 = base64.b64encode(file_bytes).decode("utf-8")
        return excel_base64
    except Exception as e:
        print(e)

def combine_answers(group):
    # item이 비어있으면 etcopinion(기타의견) 사용
    answers = group.apply(lambda r: r['item'] if str(r['item']).strip() != '' else '기타_' + str(r['etcopinion']),axis=1)
    return ", ".join(answers.unique())

def to_survey_data(r_data):
    try:
        data = json.loads(r_data)
        question_list = data.get("survey_question", [])
        respodent_list = data.get("survey_respodent_list", [])
        answer_list = data.get("survey_question_answer_list", [])

        df_question = pd.DataFrame(question_list)
        df_respondent = pd.DataFrame(respodent_list)
        df_answer = pd.DataFrame(answer_list)

        # 2. 답변 데이터에 질문 내용(question)을 결합 (questionid 기준)
        df_answer_with_q = pd.merge(
            df_answer,
            df_question[['questionid', 'question']],
            on='questionid',
            how='left'
        )

        df_pivot = (
            df_answer_with_q
            .groupby(['respondentid', 'questionid', 'question'], group_keys=False)
            .apply(combine_answers)
            .unstack(level=[1, 2])
        )

        # print(df_pivot.columns)
        # 1. MultiIndex의 첫 번째 레벨(questionid)을 기준으로 컬럼 오름차순 정렬
        df_pivot = df_pivot.sort_index(axis=1, level=0)

        qid_to_qno = {q['questionid']: q['questionno'] for q in question_list}

        # 컬럼명을 'Q1. 질문내용' 형태로 이쁘게 다듬기
        # df_pivot.columns = [f"Q{qid}_{qtxt}" for qid, qtxt in df_pivot.columns]
        # df_pivot.columns = [f"{qid_to_qno.get(qid, qid)}.{qtxt}" for qid, qtxt in df_pivot.columns]
        df_pivot.columns = [f"{qid_to_qno.get(qid, qid)}" for qid, qtxt in df_pivot.columns]
        df_pivot = df_pivot.reset_index()

        # 4. 최종적으로 응답자 정보 오른쪽에 질문별 답변 붙이기
        result_df = pd.merge(df_respondent, df_pivot, on='respondentid', how='left')
        result_df = result_df.fillna('')

        return result_df.to_dict('records')
    except Exception as e:
        raise e

def to_happycall_static_data(r_data):
    try:
        data = json.loads(r_data)
        sday = data.get("sday", '')
        eday = data.get("eday", '')
        happy_call_1 = data.get("happy_call_1", [])
        happy_call_2 = data.get("happy_call_2", [])
        survey_respondent_1 = data.get("survey_respondent_1", [])
        survey_respondent_2 = data.get("survey_respondent_2", [])

        date_list = pd.date_range(start=sday, end=eday, freq='D')
        m_data_list = [{'date_': str(ditem.strftime("%Y%m%d"))} for ditem in date_list]

        pd_m_data_list = pd.DataFrame(m_data_list)

        pd_happy_call_1 = pd.DataFrame(happy_call_1).rename(columns={'cnt_': 'cnt_h1'}) if happy_call_1 else pd.DataFrame(columns=['date_', 'cnt_h1'])
        pd_happy_call_2 = pd.DataFrame(happy_call_2).rename(columns={'cnt_': 'cnt_h2'}) if happy_call_2 else pd.DataFrame(columns=['date_', 'cnt_h2'])
        pd_survey_respondent_1 = pd.DataFrame(survey_respondent_1).rename(columns={'cnt_': 'cnt_r1'}) if survey_respondent_1 else pd.DataFrame(columns=['date_', 'cnt_r1'])
        pd_survey_respondent_2 = pd.DataFrame(survey_respondent_2).rename(columns={'cnt_': 'cnt_r2'}) if survey_respondent_2 else pd.DataFrame(columns=['date_', 'cnt_r2'])

        t_list = pd_m_data_list.merge(pd_happy_call_1, on='date_', how='left')\
                               .merge(pd_happy_call_2, on='date_', how='left') \
                               .merge(pd_survey_respondent_1, on='date_', how='left')\
                               .merge(pd_survey_respondent_2, on='date_', how='left')
        t_list = t_list.fillna(0)

        # 데이터가 비어있을 경우를 대비해 컬럼 보장 후 int 변환
        for col in ['cnt_h1', 'cnt_h2', 'cnt_r1', 'cnt_r2']:
            if col in t_list.columns:
                t_list[col] = t_list[col].astype('int')
            else:
                t_list[col] = 0

        t_list = t_list.sort_values(by=['date_'], ascending=False)
        sum_list = t_list[['cnt_h1', 'cnt_h2', 'cnt_r1', 'cnt_r2']].sum()

        return t_list.to_dict('records'), sum_list.to_dict()
    except Exception as e:
        raise e

# 1. rcheck 매핑 함수 정의
def msqr_mem_status(val):
    val = str(val).strip()
    if val == '0':
        return '미등록'
    elif val == '1':
        return '신규'
    elif val in ('2', 'N'):
        return '중복'
    elif val == '3':
        return '불가'
    elif val == '7':
        return '중복(신규)'
    else:
        return '미등록'

def to_msqr_mem_static_data(r_data):
    try:
        data = json.loads(r_data)
        r_list = data.get("qrmem_list", [])

        r_df = pd.DataFrame(r_list)

        # rcheck 값을 한글 상태로 매핑
        r_df['status'] = r_df['rcheck'].apply(msqr_mem_status)
        # print(r_df)

        # 2. 피벗 테이블 생성 ('중복' 등으로 합쳐진 항목 자동 합산)
        pivot_r_df = r_df.pivot_table(
            index='RDATE_',
            columns='status',
            values='CNT_',
            aggfunc='sum',
            fill_value=0
        )

        # print(pivot_r_df)

        # 3. 목표 컬럼 순서 정렬 및 없는 컬럼(예: '불가') 기본값 0 채우기
        col_order = ['미등록', '신규', '중복(신규)', '중복', '불가']
        for col in col_order:
            if col not in pivot_r_df.columns:
                pivot_r_df[col] = 0
        pivot_r_df = pivot_r_df[col_order]
        # print(pivot_r_df)

        # 4. 날짜별 가로 '합계' 계산
        pivot_r_df['합계'] = pivot_r_df[col_order].sum(axis=1)
        # print(pivot_r_df)

        # 1. 합계를 계산할 숫자 컬럼 목록
        num_cols = ['미등록', '신규', '중복(신규)', '중복', '불가', '합계']

        # 2. 각 컬럼별 총합 계산
        total_series = pivot_r_df[num_cols].sum()
        # print(total_series)
        # print('==================')

        # 5. '미등록/합계 (%)' 비율 계산 (반올림 정수 표기)
        ratio = (pivot_r_df['미등록'] / pivot_r_df['합계'] * 100).fillna(0).round(0).astype(int)
        pivot_r_df['미등록/합계'] = ratio.astype(str) + '%'
        # print(pivot_r_df)

        # 3. 전체 합계 기준 '미등록/합계 (%)' 비율 계산
        total_ratio = (
            round((total_series['미등록'] / total_series['합계']) * 100)
            if total_series['합계'] > 0
            else 0
        )
        total_ratio_str = f"{int(total_ratio)}%"
        # print(total_ratio_str)

        # 4-1. 컬럼 순서대로 맞춘 리스트 형태
        total_list = ['합계'] + total_series.tolist() + [total_ratio_str]
        # print(total_list)

        # 6. 인덱스 정리 (rdate 컬럼 복원)
        result_r_df = pivot_r_df.reset_index().rename(columns={'RDATE_': 'rdate'})
        result_r_df.columns.name = None
        result_r_df = result_r_df.rename(
            columns={'미등록': 'h0', '신규': 'h1', '중복(신규)': 'h7', '중복': 'h2', '불가': 'h3', '합계': 'htot', '미등록/합계': 'hrat'})
        # print(result_r_df)

        result_r_df['h0'] = result_r_df['h0'].astype('str')
        result_r_df['h1'] = result_r_df['h1'].astype('str')
        result_r_df['h7'] = result_r_df['h7'].astype('str')
        result_r_df['h2'] = result_r_df['h2'].astype('str')
        result_r_df['h3'] = result_r_df['h3'].astype('str')
        result_r_df['htot'] = result_r_df['htot'].astype('str')

        result_r_list = result_r_df.to_dict('records')
        #print(result_r_list)

        # 4-2. Key-Value 형태가 필요한 경우 (딕셔너리)
        total_dict = {
            'rdate': '합계',
            **total_series.to_dict(),
            '미등록/합계 (%)': total_ratio_str,
        }

        # 1. 변경할 컬럼명 매핑 (기존 이름: 변경할 이름)
        rename_map = {
            '미등록': 'h0',
            '신규': 'h1',
            '중복(신규)': 'h7',
            '중복': 'h2',
            '불가': 'h3',
            '합계': 'htot',
            '미등록/합계 (%)': 'hrat'
        }

        # 1. DataFrame 생성 및 컬럼명 변경
        df_total = pd.DataFrame([total_dict]).rename(columns=rename_map)
        # 2. 문자형(str)으로 변환
        # 전체 값을 문자열로 통일할 경우 (가장 간결)
        df_total = df_total.astype(str)

        # 3. 딕셔너리로 다시 추출
        n_total_list = [df_total.to_dict(orient='records')[0]]
        #print(n_total_list)

        return result_r_list, n_total_list
    except Exception as e:
        raise e

def to_msqr_rdate_static_data(r_data):
    try:
        data = json.loads(r_data)
        r_list = data.get("qrmem_list", [])
        r_df = pd.DataFrame(r_list)

        # 1. cust_id 오름차순 정렬 후 united_cust_id 중복 제거(첫 번째 행 = cust_id 최소값 유지)
        result_df = (
            r_df.sort_values("cust_id", ascending=True)
            .drop_duplicates(subset=["united_cust_id"], keep="first")
            .reset_index(drop=True)
        )
        # 2. 리스트(dict의 list)로 변환
        result_r_list = result_df.to_dict(orient="records")
        return result_r_list
    except Exception as e:
        raise e