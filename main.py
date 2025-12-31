"""
이카운트 웹 자동화 v3 - 완전 웹 기반 (엑셀 다운로드 없음)
============================================================
v2와의 차이점:
- 엑셀 다운로드 없이 웹 페이지에서 직접 데이터 읽기
- Excel Add-in 대신 웹 "웹자료올리기" 사용
- Playwright만 사용 (pyautogui, openpyxl 불필요)

흐름:
1. Playwright 로그인 (v1 로직 재사용)
2. 결제내역조회 페이지에서 테이블 데이터 읽기
3. 입금보고서 형식으로 변환 + 중복 체크
4. 입금보고서 페이지 → 웹자료올리기 → 붙여넣기
5. (TEST_MODE=False 시) F8 저장

주의: TEST_MODE = True 일 때는 F8 저장을 실행하지 않음
"""

import time
import json
from pathlib import Path
from datetime import datetime
from playwright.sync_api import sync_playwright
import pyperclip  # 클립보드 복사용

# ============================================================
# 설정 로드
# ============================================================
def load_config():
    """설정 파일 로드"""
    config_file = Path("config.json")
    if config_file.exists():
        with open(config_file, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}

config = load_config()

# 파일 경로
UPLOADED_RECORDS_FILE = Path("uploaded_records.json")
SESSION_FILE = Path("sessions/session.json")
LOG_DIR = Path("logs")
LOG_DIR.mkdir(exist_ok=True)

# URL 설정
LOGIN_URL = config.get("urls", {}).get("login", "https://login.ecount.com/")
PAYMENT_QUERY_PAGE = config.get("urls", {}).get("payment_query_hash", "menuType=MENUTREE_000004&menuSeq=MENUTREE_002905&groupSeq=MENUTREE_000030&prgId=E040254&depth=4")
DEPOSIT_REPORT_PAGE = config.get("urls", {}).get("deposit_report_hash", "menuType=MENUTREE_000001&menuSeq=MENUTREE_000069&groupSeq=MENUTREE_000010&prgId=E010403&depth=3")

# 로그인 정보
CREDENTIALS = config.get("credentials", {})

# 설정
TEST_MODE = config.get("settings", {}).get("test_mode", True)
HEADLESS_MODE = config.get("settings", {}).get("headless_mode", False)

# ============================================================
# 중복 체크 함수
# ============================================================
def load_uploaded_records():
    """업로드 기록 로드"""
    if UPLOADED_RECORDS_FILE.exists():
        try:
            with open(UPLOADED_RECORDS_FILE, 'r', encoding='utf-8') as f:
                return set(json.load(f))
        except:
            return set()
    return set()

def save_uploaded_records(records):
    """업로드 기록 저장"""
    with open(UPLOADED_RECORDS_FILE, 'w', encoding='utf-8') as f:
        json.dump(list(records), f, ensure_ascii=False, indent=2)

# ============================================================
# 메인 자동화 클래스
# ============================================================
class EcountWebAutomationV3:
    def __init__(self):
        self.playwright = None
        self.browser = None
        self.context = None
        self.page = None
        
        # 로그 파일 설정
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        self.log_file = LOG_DIR / f"v3_run_{timestamp}.log"
        
    def log(self, message):
        """로그 출력 (콘솔 + 파일)"""
        timestamp = datetime.now().strftime('%H:%M:%S')
        log_line = f"[{timestamp}] {message}"
        print(log_line)
        
        # 파일에도 저장
        try:
            with open(self.log_file, 'a', encoding='utf-8') as f:
                f.write(log_line + '\n')
        except:
            pass
    
    # --------------------------------------------------------
    # 브라우저 및 세션 관리
    # --------------------------------------------------------
    def start_browser(self, headless=None):
        """브라우저 시작"""
        if headless is None:
            headless = HEADLESS_MODE
        
        self.log(f"🌐 브라우저 시작 중... (headless={headless})")
        self.playwright = sync_playwright().start()
        self.browser = self.playwright.chromium.launch(
            headless=headless,
            slow_mo=300
        )
        self.context = self.browser.new_context()
        self.page = self.context.new_page()
        self.log("✅ 브라우저 시작 완료")
    
    def load_session(self) -> bool:
        """저장된 세션 로드"""
        if not SESSION_FILE.exists():
            self.log("ℹ️ 저장된 세션 없음")
            return False
        
        try:
            with open(SESSION_FILE, 'r', encoding='utf-8') as f:
                session_data = json.load(f)
            
            if 'cookies' in session_data:
                self.context.add_cookies(session_data['cookies'])
                self.log("📋 세션 쿠키 로드 완료")
                
                saved_url = session_data.get('url', 'https://loginab.ecount.com/ec5/view/erp')
                self.page.goto(saved_url, wait_until='load', timeout=30000)
                time.sleep(3)
                
                if not self.page.url.startswith('https://login.ecount.com/'):
                    self.log("✅ 저장된 세션으로 로그인 유지됨")
                    return True
                else:
                    self.log("⚠️ 세션 만료됨, 재로그인 필요")
                    return False
            return False
        except Exception as e:
            self.log(f"❌ 세션 로드 실패: {e}")
            return False
    
    def save_session(self):
        """현재 세션 저장"""
        try:
            if self.page.url.startswith('https://login.ecount.com/'):
                return
            
            cookies = self.context.cookies()
            session_data = {
                'cookies': cookies,
                'saved_at': datetime.now().isoformat(),
                'url': self.page.url
            }
            
            SESSION_FILE.parent.mkdir(exist_ok=True)
            with open(SESSION_FILE, 'w', encoding='utf-8') as f:
                json.dump(session_data, f, ensure_ascii=False, indent=2)
            
            self.log("💾 세션 저장 완료")
        except Exception as e:
            self.log(f"❌ 세션 저장 실패: {e}")
    
    def login(self) -> bool:
        """이카운트 로그인"""
        try:
            self.log(f"🔐 로그인 페이지 이동: {LOGIN_URL}")
            self.page.goto(LOGIN_URL, timeout=30000)
            time.sleep(2)
            
            # 회사코드 입력
            self.log("   회사코드 입력...")
            self.page.locator('input[name="com_code"]').fill(CREDENTIALS['company_code'])
            
            # 아이디 입력
            self.log("   아이디 입력...")
            self.page.locator('input[name="id"]').fill(CREDENTIALS['username'])
            
            # 비밀번호 입력
            self.log("   비밀번호 입력...")
            self.page.locator('input[name="passwd"]').fill(CREDENTIALS['password'])
            
            time.sleep(1)
            
            # 로그인 버튼 클릭
            self.log("   로그인 버튼 클릭...")
            self.page.locator('button[id="save"]').click()
            
            # 로그인 완료 대기
            self.page.wait_for_url(
                lambda url: not url.startswith('https://login.ecount.com/'), 
                timeout=15000
            )
            
            if self.page.url.startswith('https://login.ecount.com/'):
                self.log("❌ 로그인 실패")
                return False
            
            self.log("✅ 로그인 성공")
            time.sleep(5)
            self.save_session()
            return True
            
        except Exception as e:
            self.log(f"❌ 로그인 오류: {e}")
            return False
    
    # --------------------------------------------------------
    # 페이지 이동
    # --------------------------------------------------------
    def navigate_to_payment_query(self) -> bool:
        """결제내역조회 페이지로 이동"""
        try:
            self.log("📄 결제내역조회 페이지로 이동...")
            
            js_code = f"window.location.hash = '{PAYMENT_QUERY_PAGE}';"
            self.page.evaluate(js_code)
            
            self.log("   페이지 로딩 대기 (10초)...")
            time.sleep(10)
            
            if 'prgId=E040254' in self.page.url:
                self.log("✅ 결제내역조회 페이지 도착")
                return True
            else:
                self.log("⚠️ URL 확인 필요하지만 계속 진행")
                return True
                
        except Exception as e:
            self.log(f"❌ 페이지 이동 실패: {e}")
            return False
    
    def click_unreflected_filter(self) -> bool:
        """'미반영' 필터 클릭"""
        try:
            self.log("🔘 '미반영' 버튼 클릭...")
            
            # a 태그를 명시적으로 지정 (li, a, span 중 클릭 가능한 a 선택)
            unreflected_button = self.page.locator('a#tabUnReflect')
            unreflected_button.wait_for(state='visible', timeout=15000)
            unreflected_button.click()
            
            self.log("   데이터 로딩 대기 (10초)...")
            time.sleep(10)
            
            self.log("✅ 미반영 데이터 로드 완료")
            return True
            
        except Exception as e:
            self.log(f"❌ 미반영 버튼 클릭 실패: {e}")
            return False
    
    def navigate_to_deposit_report(self) -> bool:
        """입금보고서 페이지로 이동"""
        try:
            self.log("📄 입금보고서 페이지로 이동...")
            
            js_code = f"window.location.hash = '{DEPOSIT_REPORT_PAGE}';"
            self.page.evaluate(js_code)
            
            self.log("   페이지 로딩 대기 (5초)...")
            time.sleep(5)
            
            self.log("✅ 입금보고서 페이지 도착")
            return True
            
        except Exception as e:
            self.log(f"❌ 페이지 이동 실패: {e}")
            return False
    
    # --------------------------------------------------------
    # 데이터 읽기 및 변환
    # --------------------------------------------------------
    def read_payment_data(self) -> list:
        """결제내역조회 테이블에서 데이터 읽기"""
        self.log("📊 테이블 데이터 읽기 중...")
        
        try:
            # 각 컬럼의 모든 셀 가져오기
            date_cells = self.page.locator('span[data-column-id="SETL_REQST_DTM"]').all()
            customer_cells = self.page.locator('span[data-column-id="CUST_NM"]').all()
            amount_cells = self.page.locator('span[data-column-id="SETL_AMT"]').all()
            account_cells = self.page.locator('span[data-column-id="ACQUER_NM"]').all()
            
            row_count = len(date_cells)
            self.log(f"   발견된 행 수: {row_count}")
            
            if row_count == 0:
                self.log("ℹ️ 데이터가 없습니다")
                return []
            
            data = []
            # 첫 번째 행은 헤더이므로 건너뛰기 (i=1부터 시작)
            for i in range(1, row_count):
                try:
                    date_text = date_cells[i].inner_text().strip()
                    customer_text = customer_cells[i].inner_text().strip() if i < len(customer_cells) else ""
                    amount_text = amount_cells[i].inner_text().strip() if i < len(amount_cells) else ""
                    account_text = account_cells[i].inner_text().strip() if i < len(account_cells) else ""
                    
                    data.append({
                        'date_raw': date_text,
                        'customer': customer_text,
                        'amount': amount_text,
                        'account': account_text
                    })
                except Exception as e:
                    self.log(f"   ⚠️ 행 {i} 읽기 오류: {e}")
                    continue
            
            self.log(f"✅ {len(data)}건 데이터 읽기 완료")
            return data
            
        except Exception as e:
            self.log(f"❌ 데이터 읽기 실패: {e}")
            return []
    
    def transform_to_deposit_format(self, raw_data: list) -> tuple:
        """입금보고서 형식으로 변환 + 중복 체크"""
        self.log("🔄 데이터 변환 중...")
        
        uploaded_records = load_uploaded_records()
        self.log(f"   기존 업로드 기록: {len(uploaded_records)}건")
        
        paste_rows = []
        new_record_keys = []
        
        for row in raw_data:
            # 중복 체크용 키 (원본 날짜/시간)
            record_key = row['date_raw']
            
            if record_key in uploaded_records:
                continue  # 이미 업로드된 데이터 건너뜀
            
            # 날짜 변환 (YYYY/MM/DD 오전/오후 HH:MM:SS → YYYY-MM-DD)
            date_raw = row['date_raw']
            try:
                date_part = date_raw.split(' ')[0]  # "2025/12/10"
                date_formatted = date_part.replace('/', '-')  # "2025-12-10"
            except:
                date_formatted = date_raw
            
            # 금액 변환 (콤마 제거)
            amount = row['amount'].replace(',', '') if row['amount'] else ""
            
            if not amount:  # 금액이 없으면 건너뜀
                continue
            
            customer = row['customer']
            account = row['account']
            
            # 입금보고서 형식으로 행 구성
            # 일자, 순번, 회계전표No., 입금계좌코드, 계정코드, 거래처코드, 거래처명, 금액, 수수료, 적요명, 프로젝트, 부서
            paste_row = [
                date_formatted,                 # A: 일자
                "",                             # B: 순번
                "",                             # C: 회계전표No.
                account,                        # D: 입금계좌코드
                "1089",                         # E: 계정코드
                "",                             # F: 거래처코드
                customer,                       # G: 거래처명
                amount,                         # H: 금액
                "",                             # I: 수수료
                f"카드결제 {customer}",         # J: 적요명
                "",                             # K: 프로젝트
                ""                              # L: 부서
            ]
            
            paste_rows.append(paste_row)
            new_record_keys.append(record_key)
        
        self.log(f"✅ 새 데이터: {len(paste_rows)}건")
        return paste_rows, new_record_keys
    
    def copy_to_clipboard(self, paste_rows: list) -> bool:
        """데이터를 클립보드에 복사"""
        if not paste_rows:
            self.log("ℹ️ 복사할 데이터가 없습니다")
            return False
        
        self.log(f"📋 {len(paste_rows)}건 데이터 클립보드 복사 중...")
        
        lines = []
        for row in paste_rows:
            row_str = [str(cell) if cell is not None else "" for cell in row]
            lines.append("\t".join(row_str))
        
        clipboard_text = "\r\n".join(lines)
        
        try:
            pyperclip.copy(clipboard_text)
            self.log("✅ 클립보드 복사 완료")
            return True
        except Exception as e:
            self.log(f"❌ 클립보드 복사 실패: {e}")
            return False
    
    # --------------------------------------------------------
    # 웹자료올리기 팝업 처리
    # --------------------------------------------------------
    def open_web_uploader(self) -> bool:
        """웹자료올리기 버튼 클릭하여 팝업 열기"""
        try:
            self.log("📤 '웹자료올리기' 버튼 클릭...")
            
            uploader_button = self.page.locator('#webUploader')
            uploader_button.wait_for(state='visible', timeout=10000)
            uploader_button.click()
            
            self.log("   팝업 로딩 대기 (3초)...")
            time.sleep(3)
            
            self.log("✅ 웹자료올리기 팝업 열림")
            return True
            
        except Exception as e:
            self.log(f"❌ 웹자료올리기 버튼 클릭 실패: {e}")
            return False
    
    def paste_data_in_popup(self) -> bool:
        """팝업 내 첫 셀에 데이터 붙여넣기"""
        try:
            self.log("📋 팝업에서 첫 셀 클릭 및 붙여넣기...")
            
            # 팝업 안정화 대기
            self.log("   팝업 안정화 대기 (2초)...")
            time.sleep(2)
            
            # 팝업 내 첫 번째 입력 셀 찾기 (팝업 컨테이너 내에서)
            popup_container = self.page.locator('div[data-popup-id^="BulkUploadForm"]')
            first_cell = popup_container.locator('input.form-control').first
            
            first_cell.wait_for(state='visible', timeout=10000)
            
            # force=True로 강제 클릭 (overlay 무시)
            first_cell.click(force=True)
            first_cell.focus()
            
            time.sleep(0.5)
            
            # Ctrl+V 붙여넣기
            self.page.keyboard.press('Control+v')
            
            self.log("   붙여넣기 완료, 처리 대기 (2초)...")
            time.sleep(2)
            
            self.log("✅ 데이터 붙여넣기 완료")
            return True
            
        except Exception as e:
            self.log(f"❌ 붙여넣기 실패: {e}")
            return False
    
    def save_with_f8(self) -> bool:
        """F8 키로 저장"""
        if TEST_MODE:
            self.log("⛔ 테스트 모드: F8 저장 안 함")
            return True
        
        try:
            self.log("💾 F8 저장 실행...")
            self.page.keyboard.press('F8')
            
            self.log("   저장 처리 대기 (3초)...")
            time.sleep(3)
            
            self.log("✅ 저장 완료")
            return True
            
        except Exception as e:
            self.log(f"❌ 저장 실패: {e}")
            return False
    
    # --------------------------------------------------------
    # 메인 실행 함수
    # --------------------------------------------------------
    def run(self):
        """전체 자동화 실행"""
        print("=" * 60)
        print("🚀 이카운트 웹 자동화 v3")
        print(f"⏰ 시작 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        if TEST_MODE:
            print("⚠️  테스트 모드: F8 저장을 실행하지 않습니다")
        print("=" * 60)
        
        try:
            # 1. 브라우저 시작 및 로그인
            self.start_browser()  # HEADLESS_MODE 설정 사용
            
            if not self.load_session():
                if not self.login():
                    self.log("❌ 로그인 실패로 종료")
                    return False
            
            # 2. 결제내역조회 페이지 이동
            if not self.navigate_to_payment_query():
                return False
            
            # 3. 미반영 필터 클릭
            if not self.click_unreflected_filter():
                return False
            
            # 4. 데이터 읽기
            raw_data = self.read_payment_data()
            if not raw_data:
                self.log("ℹ️ 처리할 데이터가 없습니다")
                return True
            
            # 5. 변환 및 중복 체크
            paste_rows, new_keys = self.transform_to_deposit_format(raw_data)
            if not paste_rows:
                self.log("ℹ️ 업로드할 새 데이터가 없습니다")
                return True
            
            # 6. 클립보드 복사
            if not self.copy_to_clipboard(paste_rows):
                return False
            
            # 7. 입금보고서 페이지로 이동
            if not self.navigate_to_deposit_report():
                return False
            
            # 8. 웹자료올리기 팝업 열기
            if not self.open_web_uploader():
                return False
            
            # 9. 붙여넣기
            if not self.paste_data_in_popup():
                return False
            
            # [테스트] 붙여넣기까지만 실행 (F8 저장 전 중단)
            self.log("⏸️ 테스트 모드: 붙여넣기 완료 후 중단 (F8 저장 안 함)")
            print("\n" + "=" * 60)
            print("📋 붙여넣기 완료! 데이터를 확인하세요.")
            print("=" * 60)
            return True
            
            # 10. 저장 (TEST_MODE에 따라)
            if not self.save_with_f8():
                return False
            
            # 11. 업로드 기록 저장 (TEST_MODE=False인 경우)
            if not TEST_MODE:
                uploaded_records = load_uploaded_records()
                uploaded_records.update(new_keys)
                save_uploaded_records(uploaded_records)
                self.log(f"📝 {len(new_keys)}건 업로드 기록 저장")
            
            print("\n" + "=" * 60)
            print("🎉 자동화 완료!")
            print("=" * 60)
            return True
            
        except Exception as e:
            self.log(f"❌ 오류 발생: {e}")
            return False
        
        finally:
            print("\n종료하려면 Enter를 누르세요...")
            input()
    
    def close(self):
        """브라우저 종료"""
        if self.browser:
            self.browser.close()
        if self.playwright:
            self.playwright.stop()


# ============================================================
# 메인 실행
# ============================================================
if __name__ == "__main__":
    automation = EcountWebAutomationV3()
    try:
        automation.run()
    except KeyboardInterrupt:
        print("\n사용자가 중단했습니다.")
    finally:
        automation.close()
