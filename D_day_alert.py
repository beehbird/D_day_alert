import pandas as pd
from datetime import datetime
import pythoncom
import win32com.client as win32

# 📂 엑셀 파일 경로
excel_path = r'D:\HiDeep\Project\TSP\auluS\H-Stylus\특허\유미특허리스트\특허 국내해외리스트_유미특허_250820.xlsx'
email_path = r'D:\HiDeep\Project\TSP\auluS\H-Stylus\특허\유미특허리스트\임직원email_20250619.xlsx'

# 📧 항상 포함할 기본 수신자 이름
default_names = ['김세엽', '조영호', '김경영']

# 📅 오늘 날짜
today = datetime.today().date()

# 📤 Outlook 메일 전송 함수
def send_email(subject, body_html, to_list, outlook_app):
    mail = outlook_app.CreateItem(0)
    mail.To = ";".join(to_list)
    mail.Subject = subject
    mail.HTMLBody = body_html
    mail.Send()

try:
    # 메일 매칭용 임직원 이메일 데이터
    email_df = pd.read_excel(email_path)
    name_to_id = dict(zip(email_df['이름'], email_df['ID']))

    # 기본 수신자 이메일 생성
    default_recipients = []
    for name in default_names:
        if name in name_to_id:
            default_recipients.append(f"{name_to_id[name]}@hideep.com")

    # 특허 데이터 읽기
    df = pd.read_excel(excel_path)

    pythoncom.CoInitialize()
    outlook = win32.Dispatch('outlook.application')

    for index, row in df.iterrows():
        try:
            # 날짜 값 변환
            priority_date = pd.to_datetime(row.get('출원우선권(신규성)마감일', None), errors='coerce')
            examination_date = pd.to_datetime(row.get('심사청구 기한', None), errors='coerce')
            oa_date = pd.to_datetime(row.get('최종차수 OA 마감일', None), errors='coerce')
            payment_date = pd.to_datetime(row.get('등록료 납부기한', None), errors='coerce')

            corp_id = str(row.get('당법인관리번호', '알 수 없음'))
            main_inventor = str(row.get('주발명자', '알 수 없음'))

            if all(pd.isna(d) for d in [priority_date, examination_date, oa_date, payment_date]):
                continue

            # 날짜 변환
            def to_date(d): return d.date() if not pd.isna(d) else None
            priority_date, examination_date, oa_date, payment_date = map(to_date, [priority_date, examination_date, oa_date, payment_date])

            # D-Day 계산 (±7일 범위)
            def calc_d_days(target_date):
                if target_date is None:
                    return None
                diff = (target_date - today).days
                if diff < -7 or diff > 7:
                    return None
                return diff

            # 각 항목별 diff
            priority_diff = calc_d_days(priority_date)
            examination_diff = calc_d_days(examination_date)
            oa_diff = calc_d_days(oa_date)
            pay_diff = calc_d_days(payment_date)

            trigger = any(d is not None for d in [priority_diff, examination_diff, oa_diff, pay_diff])

            if trigger:
                # 수신자
                email_list = default_recipients.copy()
                if main_inventor in name_to_id:
                    email_list.append(f"{name_to_id[main_inventor]}@hideep.com")

                subject = f"[알림] 관리번호: {corp_id} | 주발명자: {main_inventor}"
                body_html = f"""
                <p>관리번호: {corp_id}<br>
                주발명자: {main_inventor}</p>
                <p>※ 날짜 기준 ±7일 범위 내의 기한만 표시됩니다.</p>
                """

                # 📌 최소한의 정보만 출력 (알림이 필요한 날짜만 표시)
                print("=" * 60)
                print(f"관리번호: {corp_id}")
                print(f"주발명자: {main_inventor}")
                print(f"제목: {subject}")
                print("알림 날짜:")

                if priority_diff is not None:
                    print(f" - 출원우선권 마감일: {priority_date} (D{priority_diff:+})")
                if examination_diff is not None:
                    print(f" - 심사청구 기한: {examination_date} (D{examination_diff:+})")
                if oa_diff is not None:
                    print(f" - 최종차수 OA 마감일: {oa_date} (D{oa_diff:+})")
                if pay_diff is not None:
                    print(f" - 등록료 납부기한: {payment_date} (D{pay_diff:+})")

                confirm = input("👉 발송하시겠습니까? (y/n): ").strip().lower()

                if confirm == 'y':
                    send_email(subject, body_html, email_list, outlook)
                    print(f"📧 {corp_id} 메일 발송 완료")
                else:
                    print(f"⏩ {corp_id} 메일 발송 건너뜀")

            else:
                print(f"ℹ️ {corp_id} ({main_inventor}): 아직 알림 조건 아님")

        except Exception as e:
            print(f"❌ 오류 발생 (행 {index}): {e}")

    pythoncom.CoUninitialize()

except FileNotFoundError:
    print("❌ 엑셀 파일을 찾을 수 없습니다. 경로를 확인해주세요.")
except Exception as e:
    print(f"❌ 파일 읽기 중 오류 발생: {e}")
