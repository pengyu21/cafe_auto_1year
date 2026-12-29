import subprocess
import json
from pathlib import Path
from selenium.webdriver.common.action_chains import ActionChains
import time
import os
import glob
import pyperclip
import re # [추가] 정규표현식 사용
import shutil
# import pyautogui # [제거] 이미지 업로드용 (OS 파일 다이얼로그 제어) -> 클립보드 방식으로 변경
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.options import Options

class NaverCafeBot:
    def __init__(self):
        self.driver = None
        self.port = None
        self.last_login_error = "" # auto_login 실패 사유: "captcha" / "login_page" / "error"
        self.login_blocked_since = "" # 전에 뜬 캡챠 때문에 자동 로그인을 멈춘 상태면 그 시각
        self.last_delete_error = "" # delete_all_my_posts 실패 사유
        self.last_delete_count = 0 # delete_all_my_posts로 지운 글 수
        self.last_write_error = "" # write_post 실패 시 구체적인 사유 (시트 에러 칸에 기록)

    def _clip_copy(self, text, tries=10):
        """클립보드에 텍스트 복사 (다른 프로그램이 클립보드를 잡고 있으면 잠시 뒤 재시도).
        pyperclip은 0.5초 안에 클립보드를 못 열면 바로 예외를 내서 글쓰기 전체가 실패하던 문제 방지"""
        last_err = None
        copied = False
        for _ in range(tries):
            try:
                pyperclip.copy(text)
                copied = True
                if not text or pyperclip.paste().strip() == text.strip():
                    return
            except Exception as e:
                last_err = e
            time.sleep(0.5)
        if copied:
            return # 복사는 됐는데 확인만 안 된 경우는 그대로 진행
        raise Exception(f"클립보드 사용 불가 (다른 프로그램이 사용 중): {last_err}")

    def _paste_text(self, text):
        """클립보드로 텍스트 붙여넣기 (이모지 등 send_keys 미지원 문자 대응)"""
        self._clip_copy(text)
        ActionChains(self.driver).key_down(Keys.CONTROL).send_keys('v').key_up(Keys.CONTROL).perform()

    def _write_fail(self, reason):
        """글쓰기 실패 사유 기록 + 화면 캡처 저장 (원인 확인용)"""
        self.last_write_error = reason
        print(f"-> [글쓰기 실패] {reason}")
        try:
            from datetime import datetime
            shot_dir = os.path.join(os.environ.get('USERPROFILE', os.path.expanduser('~')), 'navercafe_auto_data', 'error_screenshots')
            os.makedirs(shot_dir, exist_ok=True)
            # 오래된 캡처 정리 (최근 50장만 유지)
            shots = sorted(glob.glob(os.path.join(shot_dir, '*.png')))
            for old in shots[:-49]:
                try: os.remove(old)
                except: pass
            path = os.path.join(shot_dir, f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{self.port}.png")
            self.driver.switch_to.default_content()
            self.driver.save_screenshot(path)
            print(f"-> 실패 화면 저장: {path}")
        except Exception as e:
            print(f"-> 실패 화면 저장 실패: {e}")
        return None

    def _visible_messages(self):
        """글쓰기 화면에 떠 있는 경고/안내 문구 수집 (등록이 안 된 이유 확인용)"""
        js = """
        var sel = '[role=alert], [role=dialog], [class*=layer], [class*=popup], [class*=toast], [class*=modal], [class*=alert], [class*=error], [class*=warn]';
        var out = [];
        document.querySelectorAll(sel).forEach(function(e){
            var r = e.getBoundingClientRect();
            if (r.width > 0 && r.height > 0 && getComputedStyle(e).visibility !== 'hidden') {
                var t = (e.innerText || '').replace(/\\s+/g, ' ').trim();
                if (t && t.length < 200 && out.indexOf(t) < 0) out.push(t);
            }
        });
        return out.slice(0, 3).join(' / ');
        """
        msgs = []
        for frame in (None, "cafe_main"):
            try:
                self.driver.switch_to.default_content()
                if frame:
                    self.driver.switch_to.frame(frame)
                m = self.driver.execute_script(js)
                if m:
                    msgs.append(m)
            except Exception:
                pass
        try:
            self.driver.switch_to.default_content()
        except Exception:
            pass
        return " / ".join(msgs)[:150]

    def _grade_block_message(self):
        """등급 부족 안내 화면이면 네이버 문구 그대로 반환, 아니면 ""
        예) '등급 부족: 중급 발품사전 등급이 되시면 읽기가 가능한 게시판 입니다. (현재 등급: 새싹 발품)'"""
        js = r"""
        var t = (document.body && document.body.innerText) || '';
        var m = t.match(/[^\n]*등급이\s*되시면[^\n]*가능한\s*게시판\s*입니다\.?/);
        if (!m) return '';
        var cur = t.match(/님은\s+([^\n]+?)\s*등급이시며/);
        return m[0].trim() + (cur ? ' (현재 등급: ' + cur[1].trim() + ')' : '');
        """
        found = ""
        for frame in (None, "cafe_main"):
            try:
                self.driver.switch_to.default_content()
                if frame:
                    self.driver.switch_to.frame(frame)
                found = self.driver.execute_script(js) or ""
                if found:
                    break
            except Exception:
                pass
        try:
            self.driver.switch_to.default_content()
        except Exception:
            pass
        if found:
            print(f"-> 등급 부족 안내 감지: {found}")
            return "등급 부족: " + found[:150]
        return ""

    def _take_alerts(self):
        """떠 있는 브라우저 알림창(alert/confirm)의 문구를 읽고 닫기
        (confirm은 '취소'로 닫음 - '작성 중인 글 이어쓰기'를 수락하면 예전 임시글이 섞여 내용이 중복되므로)"""
        texts = []
        for _ in range(3):
            try:
                a = self.driver.switch_to.alert
                t = (a.text or "").strip()
                a.dismiss()
                print(f"-> 브라우저 알림창 확인: {t}")
                if t:
                    texts.append(t[:100])
                time.sleep(0.5)
            except Exception:
                break
        return texts

    @staticmethod
    def _alert_text_from(err):
        """셀레니움이 알림창 때문에 낸 예외에서 알림 문구 추출 (알림창이 자동으로 닫혀 문구를 잃는 경우 대비)"""
        t = getattr(err, "alert_text", None)
        if not t:
            m = re.search(r"Alert Text: (.+?)(?: ?Message:|$)", str(err), re.M)
            t = m.group(1) if m and m.group(1) != "None" else None
        if t:
            print(f"-> 알림창 감지: {t}")
        return [t.strip()[:100]] if t and t.strip() else []

    def _editor_image_count(self):
        """에디터에 올라간 이미지 개수 (최상위/ cafe_main 중 에디터가 있는 곳 기준)"""
        js = "return document.querySelectorAll('.se-component.se-image, .se-component.se-imageStrip').length;"
        best = 0
        for frame in (None, "cafe_main"):
            try:
                self.driver.switch_to.default_content()
                if frame:
                    self.driver.switch_to.frame(frame)
                best = max(best, self.driver.execute_script(js) or 0)
            except Exception:
                pass
        try:
            self.driver.switch_to.default_content()
        except Exception:
            pass
        return best

    def start_browser(self, port=None, profile_dir=None):
        """브라우저 실행"""
        self.port = port
        chrome_options = Options()
        # chrome_options.add_argument("--headless") # 디버깅을 위해 헤드리스 끔
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--disable-dev-shm-usage")
        
        # [봇 탐지 우회 옵션 추가]
        chrome_options.add_argument("--disable-blink-features=AutomationControlled")
        chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
        chrome_options.add_experimental_option("useAutomationExtension", False)
        
        import socket
        port_in_use = False
        if port:
            sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            result = sock.connect_ex(('127.0.0.1', int(port)))
            if result == 0:
                port_in_use = True
            sock.close()

        # [세션 유지] 포트에 떠 있는 크롬이 이 아이디의 프로필 폴더로 열린 것이 아니면 (다른 아이디/다른 프로그램)
        # 그대로 붙으면 엉뚱한 계정 세션을 쓰게 되므로 그 프로세스를 정상 종료 요청 후 끄고 이 아이디 프로필로 새로 띄움
        if port_in_use and profile_dir and not self._port_uses_profile(port, profile_dir):
            print(f"DEBUG: Port {port} is used by a different profile. Restarting with {profile_dir}")
            self._kill_port(port)
            port_in_use = False

        if port_in_use:
            print(f"DEBUG: Port {port} is already open. Attaching to existing browser.")
            # [수정] 디버거로 붙을 때는 기존 시작 옵션(excludeSwitches 등)을 넣으면 에러가 발생하므로 초기화
            attach_options = Options()
            attach_options.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
            chrome_options = attach_options
        else:
            # [봇 탐지 우회 핵심] 셀레니움으로 직접 브라우저를 띄우지 않고, 순수 크롬을 서브프로세스로 띄운 뒤 디버거로 붙음
            print("DEBUG: Launching Pure Chrome via subprocess to bypass bot detection.")
            import subprocess
            import os
            import time
            chrome_paths = [
                r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                os.path.join(os.environ.get('LOCALAPPDATA', ''), r"Google\Chrome\Application\chrome.exe")
            ]
            actual_chrome_path = None
            for path in chrome_paths:
                if os.path.exists(path):
                    actual_chrome_path = path
                    break
                    
            if actual_chrome_path and port and profile_dir:
                cmd = [
                    actual_chrome_path,
                    f"--remote-debugging-port={port}",
                    f"--user-data-dir={profile_dir}",
                    "--no-first-run",
                    "--no-default-browser-check",
                    "--disable-sync",
                ]
                subprocess.Popen(cmd)
                time.sleep(3) # 크롬이 완전히 뜰 때까지 대기
                # [수정] 디버거로 붙을 때는 기존 옵션 초기화
                attach_options = Options()
                attach_options.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
                chrome_options = attach_options
            else:
                if port:
                    chrome_options.add_argument(f"--remote-debugging-port={port}")
                if profile_dir:
                    chrome_options.add_argument(f"--user-data-dir={profile_dir}")
        
        try:
            self.driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
        except Exception as e:
            if port_in_use and ("Browser window not found" in str(e) or "chrome not reachable" in str(e) or "-32000" in str(e)):
                print(f"DEBUG: Attaching failed ({e}). Killing orphaned process on port {port} and retrying...")
                import subprocess
                try:
                    subprocess.run(f'FOR /F "tokens=5" %a in (\'netstat -ano ^| findstr :{port}\') do taskkill /F /PID %a', shell=True, capture_output=True)
                except:
                    pass
                import time
                time.sleep(1)
                
                # 재시도 (새로운 인스턴스 생성)
                retry_options = Options()
                retry_options.add_argument("--disable-gpu")
                retry_options.add_argument("--no-sandbox")
                retry_options.add_argument("--disable-dev-shm-usage")
                retry_options.add_argument("--disable-blink-features=AutomationControlled")
                retry_options.add_experimental_option("excludeSwitches", ["enable-automation"])
                retry_options.add_experimental_option("useAutomationExtension", False)
                if port:
                    retry_options.add_argument(f"--remote-debugging-port={port}")
                if profile_dir:
                    retry_options.add_argument(f"--user-data-dir={profile_dir}")
                
                self.driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=retry_options)
                port_in_use = False
            else:
                raise e
                
        self.driver.implicitly_wait(2) # 10 -> 2로 단축 (속도 개선)
        if not port_in_use:
            self.driver.maximize_window()

    def _port_uses_profile(self, port, profile_dir):
        """포트를 열고 있는 크롬의 --user-data-dir가 profile_dir인지 (확인할 수 없으면 True로 보고 기존처럼 붙음)"""
        try:
            out = subprocess.run(["netstat", "-ano", "-p", "TCP"], capture_output=True, text=True,
                                 creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0).stdout
            pid = None
            for line in out.splitlines():
                parts = line.split()
                if len(parts) >= 5 and parts[1].endswith(f":{port}") and parts[3] == "LISTENING":
                    pid = int(parts[4])
                    break
            if not pid:
                return True
            ps = (f"(Get-CimInstance Win32_Process -Filter 'ProcessId={pid}').CommandLine")
            cmd = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True,
                                 creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0).stdout
            if not cmd.strip():
                return True
            norm = lambda p: os.path.normcase(os.path.abspath(p.strip().strip('"'))).rstrip("\\/")
            import re as _re
            m = _re.search(r'--user-data-dir=("([^"]+)"|(\S+))', cmd)
            if not m:
                return False # 기본 크롬 프로필(사용자 개인 크롬 등) -> 이 아이디 것이 아님
            return norm(m.group(2) or m.group(3)) == norm(profile_dir)
        except Exception as e:
            print(f"DEBUG: profile check failed ({e}) - attaching as before")
            return True

    def _kill_port(self, port):
        """해당 포트의 크롬에 정상 종료를 요청하고, 안 꺼지면 강제 종료"""
        import socket
        try:
            import urllib.request
            # 디버깅 포트로 정상 종료 요청 (쿠키 저장되게)
            ws = None
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/version", timeout=3) as r:
                ws = json.loads(r.read().decode()).get("webSocketDebuggerUrl")
        except Exception:
            ws = None
        if ws:
            try:
                tmp = webdriver.Chrome(service=Service(ChromeDriverManager().install()),
                                       options=self._attach_options(port))
                tmp.execute_cdp_cmd("Browser.close", {})
            except Exception:
                pass
        for _ in range(20):
            with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
                if sock.connect_ex(('127.0.0.1', int(port))) != 0:
                    time.sleep(1)
                    return
            time.sleep(0.5)
        try:
            subprocess.run(f'FOR /F "tokens=5" %a in (\'netstat -ano ^| findstr :{port}\') do taskkill /F /PID %a', shell=True, capture_output=True)
        except Exception:
            pass
        time.sleep(1)

    @staticmethod
    def _attach_options(port):
        o = Options()
        o.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
        return o

    def close_browser(self, wait=10):
        # 10초 대기 (마지막 작업 결과를 확인할 수 있도록 창 유지)
        import time
        time.sleep(wait)
        
        # [세션 유지] 크롬을 강제 종료(taskkill /F)하면 방금 갱신된 로그인 쿠키가 디스크에 저장되지 않아
        # 다음에 열 때 로그인이 풀려 있는 경우가 있음 -> 먼저 크롬에 정상 종료를 요청하고 프로세스가 내려갈 때까지 기다림
        if self.driver:
            try:
                self.driver.execute_cdp_cmd("Browser.close", {})
            except:
                pass
            if self.port:
                import socket
                for _ in range(20): # 최대 10초
                    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
                        if sock.connect_ex(('127.0.0.1', int(self.port))) != 0:
                            break
                    time.sleep(0.5)
                time.sleep(1) # 쿠키/프로필 파일 쓰기 마무리 여유
            try:
                self.driver.quit()
            except:
                pass

        # 정상 종료가 안 된 잔여 크롬 프로세스만 강제 종료
        if self.port:
            import subprocess
            try:
                subprocess.run(f'FOR /F "tokens=5" %a in (\'netstat -ano ^| findstr :{self.port}\') do taskkill /F /PID %a', shell=True, capture_output=True)
            except:
                pass

    def _paste_image_from_clipboard(self, img_path: str):
        """이미지를 클립보드에 복사 (PowerShell 사용) 및 붙여넣기"""
        if not os.path.exists(img_path):
            return

        abs_path = str(Path(img_path).absolute())

        # PowerShell을 사용하여 파일 목록을 클립보드에 설정
        ps_command = (
            f"Add-Type -AssemblyName System.Windows.Forms;"
            f"$files = New-Object System.Collections.Specialized.StringCollection;"
            f"$files.Add('{abs_path}');"
            f"[System.Windows.Forms.Clipboard]::SetFileDropList($files);"
        )

        # 다른 프로그램이 클립보드를 잡고 있으면 실패하므로 몇 번 재시도
        for attempt in range(5):
            r = subprocess.run(
                ["powershell", "-command", ps_command],
                capture_output=True,
                creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
            )
            if r.returncode == 0 and not r.stderr.strip():
                break
            print(f"-> 이미지 클립보드 복사 실패, 재시도 ({attempt+1}/5)")
            time.sleep(1.0)

        time.sleep(1.0)
        
        # 브라우저에 포커스가 있는지 확인 후 붙여넣기
        try:
            ActionChains(self.driver).key_down(Keys.CONTROL).send_keys('v').key_up(Keys.CONTROL).perform()
        except Exception as e:
            print(f"이미지 붙여넣기 실패: {e}")
            
        time.sleep(3.5) # 업로드 대기

    ## ... (skip to _parse_advanced_text)

    def _parse_advanced_text(self, lines, folder_path, stage, stage_name):
        """★ 구분자를 사용하는 고급 텍스트 포맷 파싱"""
        title = ""
        content_list = []
        
        current_section = None
        current_text = [] 
        
        def flush_section():
            nonlocal title
            text_val = "".join(current_text).strip()
            print(f"DEBUG: Flushing Section '{current_section}' (Text len: {len(text_val)})")

    def login(self, user_id, user_pw):
        """네이버 로그인 (사전 로그인 프로필 사용)"""
        assert self.driver is not None
        try:
            print(f"DEBUG: Login check started for {user_id}")
            
            # 네이버 메인으로 이동하여 쿠키와 로그인 상태를 확실히 확인
            try:
                self.driver.set_page_load_timeout(15)
                self.driver.get("https://naver.com")
            except:
                pass
            time.sleep(2)
            # 네이버가 안 열렸으면(느린 인터넷 등) 쿠키를 못 읽어 로그인이 풀린 것으로 잘못 보므로 한 번 더 엶
            try:
                if "naver.com" not in (self.driver.current_url or ""):
                    self.driver.get("https://www.naver.com")
                    time.sleep(2)
            except Exception:
                pass
            
            # 1. 쿠키(NID_SES) 확인
            cookies = self.driver.get_cookies()
            has_nid_ses = any(cookie.get('name') == 'NID_SES' for cookie in cookies)
            
            # 2. 로그인 상태 확인 로직 개선
            # 네이버 메인의 UI가 변경되거나 로딩이 늦어 로그아웃 버튼을 못 찾는 경우 방지
            is_logged_in = False
            if has_nid_ses:
                # NID_SES 쿠키가 존재하면 기본적으로 사전 로그인이 유지되고 있는 것으로 판단
                is_logged_in = True
                
                try:
                    time.sleep(1)
                    # 명시적인 메인 로그인 버튼이 화면에 보인다면 세션이 만료된 것으로 교차 검증
                    login_btns = self.driver.find_elements(By.CLASS_NAME, "link_login")
                    for btn in login_btns:
                        if btn.is_displayed():
                            is_logged_in = False
                            print("NID_SES 쿠키는 존재하나 로그인 버튼이 표시되어 세션 만료로 판단합니다.")
                            break
                except:
                    pass

            if is_logged_in:
                print(f"사전 로그인 세션이 유효합니다. (포트 프로필 유지 중, ID: {user_id}) - 로그인 절차 생략")
                return True
                
            print("=========================================================")
            print("경고: 브라우저가 로그아웃 상태입니다 (사전 로그인 만료 또는 미진행).")
            print("캡챠(자동입력 방지) 발생을 막기 위해 봇이 자동으로 아이디/비밀번호를 입력하지 않습니다.")
            print("수동 브라우저 열기를 통해 네이버에 직접 로그인하신 후 다시 시도해주세요.")
            print("※ 팁: 로그인 시 '로그인 상태 유지' 체크박스를 반드시 체크해주세요!")
            print("=========================================================")
            return False

        except Exception as e:
            print(f"로그인 처리 중 에러: {e}")
            return False

    def browse_like_user(self, urls, seconds):
        """로그인 확인 뒤 바로 닫지 않고 몇 페이지를 천천히 둘러봄 (아이디를 연달아 바꾸며 로그인만 하고 닫는 패턴을 피함).
        urls를 차례로 열고 남은 시간 동안 조금씩 스크롤. 실패해도 무시"""
        import random
        urls = [u for u in urls if u]
        if not urls or seconds <= 0:
            return
        end = time.time() + seconds
        per_page = seconds / len(urls)
        for url in urls:
            if time.time() >= end:
                break
            try:
                self.driver.get(url)
            except Exception:
                continue
            page_end = min(end, time.time() + per_page)
            time.sleep(random.uniform(2, 4))
            while time.time() < page_end:
                try:
                    self.driver.execute_script("window.scrollBy(0, arguments[0]);", random.randint(-150, 450))
                except Exception:
                    break
                time.sleep(min(random.uniform(3, 8), max(0, page_end - time.time())))

    def auto_login(self, user_id, user_pw):
        """[사전 로그인 자동화] 로그인 페이지에서 아이디/비밀번호를 붙여넣고 '로그인 상태 유지'를 체크해 로그인 시도.
        업로드 하루 전에만 호출하므로 캡챠가 떠도 사용자가 직접 처리할 시간이 있음.
        성공하면 True, 캡챠/기기 인증/비밀번호 오류 등으로 로그인 페이지에 머무르면 False"""
        assert self.driver is not None
        self.last_login_error = ""
        try:
            self.driver.get("https://nid.naver.com/nidlogin.login")
            time.sleep(2)

            pw_input = self.fill_login_form(user_id, user_pw)

            # 로그인 버튼 (신규 화면: loginBtn_column / loginBtn_row 중 보이는 것, 구 화면: log.login)
            login_btn = None
            for btn_id in ("loginBtn_column", "loginBtn_row", "log.login"):
                for elem in self.driver.find_elements(By.ID, btn_id):
                    if elem.is_displayed():
                        login_btn = elem
                        break
                if login_btn:
                    break
            if login_btn:
                login_btn.click()
            else:
                pw_input.send_keys(Keys.ENTER)

            if not self._wait_login_result():
                if self._has_captcha():
                    self.last_login_error = "captcha"
                    print("캡챠(자동입력 방지)가 떠서 자동 로그인 불가 - 캡챠로 수동로그인 필요")
                else:
                    self.last_login_error = "login_page"
                    print("자동 로그인 실패 (비밀번호 오류 또는 추가 인증 필요)")
                return False

            # 크롬의 '비밀번호를 저장하시겠습니까?' 팝업 → 저장
            self._click_chrome_save_password()

            # 로그인 후 '자주 사용하는 기기 등록' / 로그인 정보 저장 화면이 뜨면 모두 저장(등록)
            self._accept_save_prompts()

            if self.login(user_id, user_pw):
                return True
            self.last_login_error = "captcha" if self._has_captcha() else "login_page"
            return False

        except Exception as e:
            try:
                pyperclip.copy("")
            except:
                pass
            self.last_login_error = "captcha" if self._has_captcha() else "error"
            print(f"자동 로그인 처리 중 에러: {e}")
            return False

    def _wait_login_result(self, timeout=15):
        """로그인 버튼을 누른 뒤 로그인 화면을 벗어날 때까지 기다림 (벗어나면 True).
        4초만 기다리고 판단하면 화면 전환이 느릴 때 로그인 실패로 잘못 처리됨. 캡챠가 보이면 바로 False"""
        end = time.time() + timeout
        time.sleep(3)
        while True:
            if "nidlogin" not in (self.driver.current_url or ""):
                return True
            if time.time() >= end or self._captcha_signs():
                return False
            time.sleep(1)

    def fill_login_form(self, user_id, user_pw):
        """현재 로그인 화면에 아이디/비밀번호를 붙여넣고 '로그인 상태 유지'를 체크 (로그인 버튼은 누르지 않음).
        비밀번호 입력칸을 반환"""
        id_input = self.driver.find_element(By.ID, "id")
        pw_input = self.driver.find_element(By.ID, "pw")

        # 봇 탐지 우회: send_keys 대신 클립보드 붙여넣기
        try:
            for elem, value in ((id_input, user_id), (pw_input, user_pw)):
                elem.click()
                elem.send_keys(Keys.CONTROL, 'a')
                elem.send_keys(Keys.DELETE)
                self._paste_text(value)
                time.sleep(1)
        finally:
            try:
                self._clip_copy("") # 비밀번호가 클립보드에 남지 않도록 비움
            except Exception:
                pass

        # 로그인 상태 유지 체크 (신규 화면: loginStay, 구 화면: keep)
        try:
            keeps = self.driver.find_elements(By.ID, "loginStay") or self.driver.find_elements(By.ID, "keep")
            if not keeps:
                raise Exception("로그인 상태 유지 체크박스 없음")
            keep_checkbox = keeps[0]
            keep_id = keep_checkbox.get_attribute("id")
            if keep_checkbox.tag_name == "div":
                if keep_checkbox.get_attribute("aria-checked") == "false":
                    self.driver.execute_script("arguments[0].click();", keep_checkbox)
            elif not keep_checkbox.is_selected():
                labels = self.driver.find_elements(By.XPATH, f"//label[@for='{keep_id}']")
                self.driver.execute_script("arguments[0].click();", labels[0] if labels else keep_checkbox)
            time.sleep(0.5)
        except Exception as e:
            print(f"로그인 상태 유지 체크박스 처리 실패 (무시됨): {e}")
        return pw_input

    def _captcha_signs(self):
        """네이버 로그인 화면에 캡챠가 실제로 떠 있으면 근거 문자열, 아니면 "".
        캡챠 이미지 / 정답 입력칸 / 안내 문구 중 두 가지 이상이 눈에 보일 때만 캡챠로 봄
        (한 가지만 보고 판단하면 빈 틀이나 안내 문구 때문에 오탐이 남)"""
        js = r"""
        function shown(e){
            var r = e.getBoundingClientRect();
            if (r.width <= 2 || r.height <= 2 || r.right + scrollX <= 0 || r.bottom + scrollY <= 0) return false;
            for (var n = e; n && n.nodeType === 1; n = n.parentElement) {
                var s = getComputedStyle(n);
                if (s.display === 'none' || s.visibility === 'hidden' || s.opacity === '0') return false;
            }
            return true;
        }
        var hits = [];
        var img = Array.from(document.querySelectorAll("img[id*='captcha' i], img[class*='captcha' i], img[src*='captcha' i], canvas[id*='captcha' i]"))
            .find(function(e){ return shown(e) && e.getBoundingClientRect().width > 40 && (e.tagName !== 'IMG' || e.naturalWidth > 1); });
        if (img) hits.push('이미지:' + (img.id || img.className));
        var inp = Array.from(document.querySelectorAll('input')).find(function(e){
            return ['hidden', 'checkbox', 'radio', 'button', 'submit'].indexOf(e.type) < 0 && e.id !== 'id' && e.id !== 'pw' &&
                   /captcha|rcpt/i.test(e.id + ' ' + e.name + ' ' + e.className) && shown(e);
        });
        if (inp) hits.push('입력칸:' + (inp.id || inp.name));
        if (/자동\s?입력\s?방지|정답을\s?입력/.test(document.body.innerText || '')) hits.push('안내 문구');
        return hits.length >= 2 ? hits.join(', ') : '';
        """
        try:
            if "nid.naver.com" not in (self.driver.current_url or ""):
                return ""
            return self.driver.execute_script(js) or ""
        except Exception:
            return ""

    def _has_captcha(self):
        """캡챠가 떠 있으면 근거를 로그에 남기고 화면을 캡처한 뒤 True"""
        hits = self._captcha_signs()
        if not hits:
            return False
        print(f"캡챠 감지 근거: {hits}")
        self._save_captcha_shot()
        return True

    def _save_captcha_shot(self):
        """캡챠로 판단한 화면을 저장 (오탐 여부 확인용, 최근 30장만 유지)"""
        try:
            from datetime import datetime
            shot_dir = os.path.join(os.environ.get('USERPROFILE', os.path.expanduser('~')), 'navercafe_auto_data', 'captcha_screenshots')
            os.makedirs(shot_dir, exist_ok=True)
            for old in sorted(glob.glob(os.path.join(shot_dir, '*.png')))[:-29]:
                try: os.remove(old)
                except: pass
            path = os.path.join(shot_dir, f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{self.port}.png")
            self.driver.save_screenshot(path)
            print(f"캡챠 화면 저장: {path}")
        except Exception as e:
            print(f"캡챠 화면 저장 실패: {e}")

    def _browser_pid(self):
        """디버깅 포트를 열고 있는 크롬 메인 프로세스 PID (팝업 창을 이 브라우저 것으로 한정하기 위함)"""
        if not self.port:
            return None
        try:
            out = subprocess.run(["netstat", "-ano", "-p", "TCP"], capture_output=True, text=True).stdout
            for line in out.splitlines():
                parts = line.split()
                if len(parts) >= 5 and parts[1].endswith(f":{self.port}") and parts[3] == "LISTENING":
                    return int(parts[4])
        except:
            pass
        return None

    def _click_chrome_save_password(self, timeout=8):
        """크롬의 '비밀번호를 저장하시겠습니까?' 말풍선에서 '저장' 클릭.
        브라우저 UI라서 Selenium으로는 누를 수 없어 윈도우 UI 자동화(uiautomation)로 처리. 실패해도 로그인에는 영향 없음."""
        try:
            import uiautomation as auto
        except Exception as e:
            print(f"비밀번호 저장 팝업 처리 불가 (uiautomation 없음): {e}")
            return False

        pid = self._browser_pid()
        prompt_words = ("비밀번호를 저장", "Save password")
        end = time.time() + timeout
        while time.time() < end:
            try:
                for win in auto.GetRootControl().GetChildren():
                    if win.ClassName != "Chrome_WidgetWin_1":
                        continue
                    if pid and win.ProcessId != pid:
                        continue
                    prompt = win.Control(searchDepth=15, Compare=lambda c, d: any(w in (c.Name or "") for w in prompt_words))
                    if not prompt.Exists(0, 0):
                        continue
                    btn = win.ButtonControl(searchDepth=15, Compare=lambda c, d: c.Name in ("저장", "Save"))
                    if btn.Exists(0, 0):
                        try:
                            btn.GetInvokePattern().Invoke()
                        except:
                            btn.Click(simulateMove=False)
                        print("크롬 '비밀번호 저장' 팝업에서 '저장'을 눌렀습니다.")
                        time.sleep(1)
                        return True
            except Exception as e:
                print(f"비밀번호 저장 팝업 처리 중 오류 (무시됨): {e}")
                return False
            time.sleep(1)
        print("크롬 '비밀번호 저장' 팝업이 뜨지 않아 넘어갑니다. (이미 저장된 경우 등)")
        return False

    def _accept_save_prompts(self, max_pages=3):
        """로그인 직후 네이버가 띄우는 '새로운 기기 등록', '로그인 정보 저장' 화면에서 등록/저장 버튼 클릭"""
        for _ in range(max_pages):
            try:
                if "nid.naver.com" not in self.driver.current_url or "nidlogin" in self.driver.current_url:
                    return
                clicked = False
                # 기기 등록 화면의 '등록' 버튼 (id: new.save)
                for elem in self.driver.find_elements(By.ID, "new.save"):
                    if elem.is_displayed():
                        self.driver.execute_script("arguments[0].click();", elem)
                        clicked = True
                        break
                if not clicked:
                    for elem in self.driver.find_elements(By.XPATH, "//a | //button | //input[@type='button' or @type='submit']"):
                        text = (elem.text or elem.get_attribute("value") or "").strip()
                        if text in ("등록", "저장", "기기 등록", "저장하기", "등록하기") and elem.is_displayed():
                            self.driver.execute_script("arguments[0].click();", elem)
                            clicked = True
                            break
                if not clicked:
                    return
                print(f"로그인 저장/기기 등록 화면에서 '저장(등록)'을 눌렀습니다. ({self.driver.current_url})")
                time.sleep(3)
            except Exception as e:
                print(f"저장/등록 화면 처리 실패 (무시됨): {e}")
                return

    def navigate_to_cafe(self, cafe_url):
        """카페 접속"""
        assert self.driver is not None
        try:
            self.driver.get(cafe_url)
            time.sleep(2)
            return True
        except Exception as e:
            print(f"카페 접속 실패: {e}")
            return False

    def enter_board(self, board_name):
        """게시판 진입 (좌측 메뉴 or 상단 메뉴 검색)"""
        try:
            # 1. 양끝 공백 제거 (구글 시트 입력값 등 대비)
            board_name = board_name.strip()
            
            # 2. 'cafe_main' 프레임 탈출 (메뉴는 보통 메인 프레임 바깥)
            try:
                self.driver.switch_to.default_content()
            except Exception as e:
                print(f"DEBUG: default_content 전환 중 예외 발생 (무시): {e}")

            # 3. WebDriverWait를 활용하여 요소를 대기하며 다양한 경로로 탐색
            board_link = None
            locators = [
                (By.XPATH, f"//a[contains(normalize-space(text()), '{board_name}')]"),
                (By.XPATH, f"//a[contains(., '{board_name}')]"),
                (By.PARTIAL_LINK_TEXT, board_name)
            ]
            
            last_err = None
            for by, value in locators:
                try:
                    # 속도 단축을 위해 최대 5초 동안만 대기하며 탐색
                    board_link = WebDriverWait(self.driver, 5).until(
                        EC.presence_of_element_located((by, value))
                    )
                    if board_link:
                        break
                except Exception as e:
                    last_err = e
                    continue

            if not board_link:
                print(f"게시판 '{board_name}' 링크를 찾을 수 없습니다. 정확한 이름을 확인해주세요. (상세: {last_err})")
                return False

            # 같은 이름이 여러 곳에 있으면(최근 글 제목, 즐겨찾기 등) 실제 게시판 주소(menuid)를 가진 메뉴 링크를 고름
            # (href가 '#'인 링크를 눌러 카페 메인에 그대로 머문 채 글쓰기로 넘어가 '게시판 목록에 머무름'으로 실패하던 문제)
            board_link = self._pick_board_link(board_name) or board_link
            start_url = ""
            try:
                start_url = self.driver.current_url
            except Exception:
                pass

            # 4. 화면에 보이도록 스크롤 이동
            try:
                self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", board_link)
                time.sleep(0.5)
            except:
                pass

            # 클릭 전에 target_href 미리 획득
            target_href = None
            try:
                target_href = board_link.get_attribute("href")
            except:
                pass

            # 5. 클릭 시도 (일반 클릭 -> 실패 시 JS 강제 클릭 또는 타임아웃 예외 처리)
            try:
                board_link.click()
            except Exception as click_err:
                # 렌더러/페이지 로딩 15초 타임아웃 발생 시 대응
                is_timeout = "timeout" in str(click_err).lower()
                if is_timeout:
                    print(f"게시판 '{board_name}' 클릭 중 페이지 로드 타임아웃 발생 (이동 여부 검증 후 진행).")
                    time.sleep(2)
                    current_url = self.driver.current_url
                    
                    # 1) target_href와 현재 URL 비교 (menuid 매칭)
                    if target_href:
                        from urllib.parse import urlparse, parse_qs
                        try:
                            target_query = parse_qs(urlparse(target_href).query)
                            current_query = parse_qs(urlparse(current_url).query)
                            
                            # 'search.menuid' 또는 'menuid' 값 추출
                            target_menu = target_query.get('search.menuid', [None])[0] or target_query.get('menuid', [None])[0]
                            current_menu = current_query.get('search.menuid', [None])[0] or current_query.get('menuid', [None])[0]
                            
                            if target_menu and target_menu == current_menu:
                                print(f"-> URL menuid가 일치함 ({target_menu}). 게시판 진입 성공 처리합니다.")
                                return True
                        except Exception as parse_err:
                            print(f"-> URL 파싱 에러 (무시): {parse_err}")
                            
                        if target_href in current_url or current_url in target_href:
                            print("-> 대상 URL이 매칭되어 진입 성공 처리합니다.")
                            return True
                    
                    # 2) 페이지 내 게시판 관련 엘리먼트 존재 여부 검사
                    try:
                        self.driver.switch_to.default_content()
                        if self.driver.find_elements(By.CSS_SELECTOR, "#cafe_content, .article-board, a.BaseButtonLink"):
                            print("-> 게시판 화면 요소가 감지되어 진입 성공 처리합니다.")
                            return True
                            
                        # 구형 레이아웃 대응: cafe_main 프레임 내부 검사 추가
                        try:
                            self.driver.switch_to.frame("cafe_main")
                            if self.driver.find_elements(By.CSS_SELECTOR, "#cafe_content, .article-board, a.BaseButtonLink"):
                                print("-> cafe_main 프레임에서 게시판 화면 요소가 감지되어 진입 성공 처리합니다.")
                                self.driver.switch_to.default_content()
                                return True
                            self.driver.switch_to.default_content()
                        except:
                            self.driver.switch_to.default_content()
                    except:
                        pass
                
                # 타임아웃이 아니거나, 타임아웃인데 페이지 이동이 확인되지 않은 경우 JS 클릭 시도
                print(f"게시판 '{board_name}' 일반 클릭 실패 ({click_err}). JS 클릭으로 재시도합니다.")
                try:
                    self.driver.execute_script("arguments[0].click();", board_link)
                except Exception as js_err:
                    # 이미 일반 클릭으로 이동하여 엘리먼트가 stale 상태가 된 경우도 성공 처리
                    err_msg = repr(js_err).lower() + " " + str(js_err).lower()
                    if "stale" in err_msg:
                        print("-> JS 클릭 시 stale element 에러 발생 (이미 페이지가 이동됨). 진입 성공 처리합니다.")
                        return True
                    print(f"게시판 '{board_name}' JS 클릭 실패: {js_err}")
                    return False

            time.sleep(2)
            return self._confirm_board_entered(board_name, target_href, start_url)

        except Exception as e:
            print(f"게시판 진입 에러: {e}")
            return False

    @staticmethod
    def _board_menu_id(url):
        """게시판 주소에서 menuid 추출 (?search.menuid=12 / ?menuid=12 / /menus/12)"""
        import re
        if not url:
            return None
        m = re.search(r'(?:search\.)?menuid=(\d+)', url, re.I) or re.search(r'/menus/(\d+)', url)
        return m.group(1) if m else None

    def _pick_board_link(self, board_name):
        """이름이 같은 링크 중 게시판 주소(menuid)가 있는 링크를 고름. 이름이 정확히 같은 것을 우선"""
        try:
            self.driver.switch_to.default_content()
            cands = self.driver.find_elements(By.XPATH, f"//a[contains(normalize-space(.), '{board_name}')]")
        except Exception:
            return None
        best, best_score = None, -1
        for a in cands:
            try:
                href = a.get_attribute("href") or ""
                if not self._board_menu_id(href):
                    continue
                text = " ".join((a.text or a.get_attribute("textContent") or "").split())
                score = (2 if text == board_name else 0) + (1 if a.is_displayed() else 0)
                if score > best_score:
                    best, best_score = a, score
            except Exception:
                continue
        if best is not None:
            try:
                print(f"게시판 링크 선택: {best.get_attribute('href')}")
            except Exception:
                pass
        return best

    def _on_board_page(self, target_href, start_url):
        """게시판으로 실제로 이동했는지 확인"""
        try:
            self.driver.switch_to.default_content()
            cur = self.driver.current_url
        except Exception:
            return False
        want = self._board_menu_id(target_href)
        if want:
            if self._board_menu_id(cur) == want:
                return True
            # 구형 레이아웃: 바깥 주소는 그대로이고 cafe_main 프레임 안에서 게시판이 열림
            try:
                self.driver.switch_to.frame("cafe_main")
                inner = self.driver.execute_script("return location.href;") or ""
                self.driver.switch_to.default_content()
                if self._board_menu_id(inner) == want:
                    return True
            except Exception:
                try:
                    self.driver.switch_to.default_content()
                except Exception:
                    pass
            return False
        # menuid를 모르는 링크면 주소가 바뀌었는지만 확인 ('#'만 붙은 것은 이동 아님)
        return bool(cur) and cur.rstrip('#') != (start_url or "").rstrip('#')

    def _confirm_board_entered(self, board_name, target_href, start_url):
        """클릭 뒤 게시판으로 이동했는지 확인하고, 안 됐으면 게시판 주소로 직접 이동"""
        deadline = time.time() + 8
        while time.time() < deadline:
            if self._on_board_page(target_href, start_url):
                return True
            time.sleep(1)
        if target_href and self._board_menu_id(target_href):
            print(f"게시판 '{board_name}' 클릭 후 화면이 바뀌지 않아 게시판 주소로 직접 이동합니다: {target_href}")
            try:
                self.driver.switch_to.default_content()
                self.driver.get(target_href)
                time.sleep(3)
                if self._on_board_page(target_href, start_url):
                    return True
            except Exception as e:
                print(f"게시판 주소 직접 이동 실패: {e}")
        try:
            cur = self.driver.current_url
        except Exception:
            cur = ""
        print(f"게시판 '{board_name}'으로 이동하지 못했습니다. (현재 주소: {cur}, 링크: {target_href})")
        return False

    # 화면에 보이는 요소만 고르는 공통 JS
    _JS_SHOWN = r"""
    function shown(e){
        var r = e.getBoundingClientRect(), s = getComputedStyle(e);
        return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
    }
    function txt(e){ return (e.innerText || e.value || '').replace(/\s+/g, '').trim(); }
    """

    # '내가 쓴 게시글' 목록 읽기: 체크박스가 있는 글 줄 {ids(글 번호), checked(선택된 수), empty}
    # 글 번호는 제목 링크 주소에 없을 수도 있어, 화면에 보이는 번호와 체크박스 값에서도 찾음
    _JS_MY_ROWS = _JS_SHOWN + r"""
    function aid(h){
        var m = /\/articles\/(\d+)/.exec(h) || /[?&]articleid=(\d+)/i.exec(h) || /cafe\.naver\.com\/[^\/?#]+\/(\d+)(?:[?#]|$)/.exec(h);
        return m ? m[1] : null;
    }
    function labelOf(box){
        return (box.id && document.querySelector('label[for="' + CSS.escape(box.id) + '"]')) || box.closest('label');
    }
    function findAll(){ // '전체선택' 체크박스
        return Array.from(document.querySelectorAll("input[type='checkbox']")).find(function(b){
            if (b.id === 'chk_all') return true;
            var l = labelOf(b);
            return (l && /^전체선택$/.test(txt(l))) || (b.parentElement && /^전체선택$/.test(txt(b.parentElement)));
        }) || null;
    }
    function rows(){
        var all = findAll(), out = [], seen = {};
        document.querySelectorAll("input[type='checkbox']").forEach(function(box){
            if (box === all) return;
            var row = box.closest('tr, li');
            if (!row || !shown(row)) return;
            var id = null;
            row.querySelectorAll('a[href]').forEach(function(a){ id = id || aid(a.href); });
            if (!id && all) { // 전체선택이 있는 목록에서만 화면의 글 번호 / 체크박스 값으로 판단
                var m = /^\s*(\d{1,12})(?=\s)/.exec(row.innerText || '') || /(\d+)$/.exec(box.id || '') || /^(\d+)$/.exec(box.value || '');
                id = m ? m[1] : null;
            }
            if (id && !seen[id]) { seen[id] = 1; out.push({id: id, box: box}); }
        });
        return out;
    }
    """
    _JS_MY_LIST = _JS_MY_ROWS + r"""
    var list = rows(), body = document.body ? document.body.innerText : '';
    var none = /작성(하신|한)\s*(게시)?글이\s*없습니다/.test(body) ||
               (/작성\s*글/.test(body) && /글이\s*없습니다/.test(body)); // 카페 첫 화면의 '게시글이 없습니다'에 속지 않게
    return {ids: list.map(function(r){ return r.id; }),
            checked: list.filter(function(r){ return r.box.checked; }).length,
            empty: !list.length && none};
    """
    # '전체선택'을 누름 (이미 선택돼 있으면 그대로)
    _JS_CHECK_ALL = _JS_MY_ROWS + r"""
    var all = findAll();
    if (all && !all.checked) (labelOf(all) || all).click();
    return !!all;
    """
    # 전체선택으로 선택되지 않은 줄만 하나씩 선택
    _JS_CHECK_REST = _JS_MY_ROWS + r"""
    rows().forEach(function(r){ if (!r.box.checked) r.box.click(); });
    """

    def _delete_fail(self, reason):
        """기존 글 삭제 실패 사유 기록 + 화면 캡처/HTML 저장 (네이버 화면이 바뀌었는지 확인용)"""
        self.last_delete_error = reason
        print(f"-> [기존 글 삭제 실패] {reason}")
        try:
            from datetime import datetime
            shot_dir = os.path.join(os.environ.get('USERPROFILE', os.path.expanduser('~')), 'navercafe_auto_data', 'delete_screenshots')
            os.makedirs(shot_dir, exist_ok=True)
            for ext in ('*.png', '*.html'):
                for old in sorted(glob.glob(os.path.join(shot_dir, ext)))[:-19]:
                    try: os.remove(old)
                    except Exception: pass
            base = os.path.join(shot_dir, f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{self.port}")
            with open(base + ".html", "w", encoding="utf-8") as f:
                f.write(self.driver.page_source) # 지금 보고 있는 프레임의 내용
            self.driver.switch_to.default_content()
            self.driver.save_screenshot(base + ".png")
            print(f"-> 삭제 실패 화면 저장: {base}.png")
        except Exception as e:
            print(f"-> 삭제 실패 화면 저장 실패: {e}")

    def _safe_get(self, url):
        """페이지 이동 (로딩 시간 초과는 무시하고, 뜬 알림창 문구를 반환)"""
        from selenium.common.exceptions import UnexpectedAlertPresentException
        texts = []
        try:
            self.driver.get(url)
        except UnexpectedAlertPresentException as e:
            texts += self._alert_text_from(e)
        except Exception as e:
            print(f"페이지 로딩 지연 (계속 진행): {str(e).splitlines()[0][:100]}")
        time.sleep(2)
        return texts + self._take_alerts()

    def _each_context(self):
        """바깥 화면과 cafe_main 프레임을 차례로 선택 (새 카페 화면은 프레임이 없을 수 있음)"""
        for frame in ("cafe_main", None):
            try:
                self.driver.switch_to.default_content()
                if frame:
                    self.driver.switch_to.frame(frame)
            except Exception:
                continue
            yield frame

    # 카페 회원이 아닐 때만 보이는 버튼으로 가입 상태를 판단 (글쓰기 버튼과 '내가 쓴 게시글' 메뉴는 회원에게만 보임)
    _JS_CAFE_ACCESS = _JS_SHOWN + r"""
    var els = Array.from(document.querySelectorAll('a, button')).filter(shown);
    function has(re){ return els.some(function(e){ return re.test(txt(e)); }); }
    if (has(/^내가쓴(게시글|글)/)) return '';
    if (els.some(function(e){ return txt(e) === '로그인' && (e.id === 'gnb_login_button' || /nidlogin/.test(e.href || '')); })) return 'logged_out';
    if (has(/^(카페)?가입(신청중|승인대기중?|대기중|신청취소)$/)) return 'waiting';
    if (has(/^카페가입(하기|신청|신청하기)$/)) return 'not_member';
    return '';
    """

    def cafe_access_problem(self, timeout=5):
        """지금 열린 카페에서 이 아이디가 글을 쓸 수 없는 상태면 'not_member' / 'waiting' / 'logged_out', 아니면 "".
        화면이 뜨는 중에 잠깐 보이는 버튼에 속지 않게, timeout 동안 지켜보고 마지막 3번이 모두 같을 때만 인정"""
        seen = []
        end = time.time() + timeout
        while time.time() < end or len(seen) < 3:
            try:
                self.driver.switch_to.default_content()
                seen.append(self.driver.execute_script(self._JS_CAFE_ACCESS) or "")
            except Exception:
                seen.append("")
            time.sleep(1)
        return seen[-1] if len(set(seen[-3:])) == 1 else ""

    CAFE_ACCESS_TEXT = {
        "not_member": "카페 미가입: 이 아이디는 카페 회원이 아님 - 카페 가입 후 다시 예약하세요",
        "waiting": "카페 미가입: 가입 신청 후 승인 대기 중 - 가입이 승인되면 다시 예약하세요",
        "logged_out": "카페 화면에서 로그인이 풀려 있음 - 수동 브라우저 열기로 다시 로그인하세요",
    }

    def _open_my_posts(self, cafe_url):
        """카페에서 '나의활동 > 내가 쓴 게시글'을 엶. 메뉴를 눌렀으면 True"""
        self._safe_get(cafe_url)
        js = self._JS_SHOWN + r"""
        return Array.from(document.querySelectorAll('a, button')).filter(function(e){
            return shown(e) && /^내가쓴(게시글|글)(보기)?[\d,개()+]*(새글)?$/.test(txt(e));
        })[0] || null;
        """
        self.driver.switch_to.default_content()
        for _ in range(6): # 카페 화면이 늦게 뜨는 경우까지 기다림 (약 15초)
            link = self.driver.execute_script(js)
            if not link:
                # '나의활동' 탭을 열어야 메뉴가 보임
                for tab in self.driver.find_elements(By.CSS_SELECTOR, ".tit-action") + \
                        self.driver.find_elements(By.XPATH, "//*[self::a or self::button][contains(normalize-space(.), '나의활동') or contains(normalize-space(.), '나의 활동')]"):
                    try:
                        if tab.is_displayed():
                            try:
                                tab.click()
                            except Exception: # 공지 팝업 등에 가려 클릭이 안 되면 JS로 누름
                                self.driver.execute_script("arguments[0].click();", tab)
                            break
                    except Exception:
                        continue
                time.sleep(1.5)
                link = self.driver.execute_script(js)
            if link:
                before = set(self.driver.window_handles)
                try:
                    link.click()
                except Exception:
                    self.driver.execute_script("arguments[0].click();", link)
                time.sleep(3)
                new = [h for h in self.driver.window_handles if h not in before]
                if new: # 새 탭으로 열리면 그 주소를 원래 탭에서 엶
                    main = self.driver.current_window_handle
                    self.driver.switch_to.window(new[0])
                    url = self.driver.current_url
                    self.driver.close()
                    self.driver.switch_to.window(main)
                    self._safe_get(url)
                return True
            time.sleep(1)
        return False

    def _read_my_list(self, timeout=12):
        """내가 쓴 글 목록을 읽음. 목록이나 '글 없음'이 보일 때까지 기다리고, 못 읽으면 None.
        성공하면 목록이 있는 프레임이 선택된 상태로 끝남"""
        end = time.time() + timeout
        empty_seen = 0 # 목록이 뜨기 전에 잠깐 '없음'으로 보이는 경우가 있어 연속 3번 확인
        while time.time() < end:
            empty = None
            for _ in self._each_context():
                try:
                    data = self.driver.execute_script(self._JS_MY_LIST)
                except Exception:
                    continue
                if data and data['ids']:
                    return data
                if data and data['empty']:
                    empty = data
            empty_seen = empty_seen + 1 if empty else 0
            if empty_seen >= 3:
                return empty
            time.sleep(1)
        return None

    def _confirm_delete(self, timeout=6):
        """삭제 버튼을 누른 뒤 뜨는 확인창을 처리 (브라우저 알림창 / 화면 안의 창). 알림 문구 목록을 반환"""
        texts = []
        js = self._JS_SHOWN + r"""
        var layers = Array.from(document.querySelectorAll('[role=dialog], [role=alertdialog], [class*="modal" i], [class*="layer" i], [class*="popup" i], [class*="dialog" i]')).filter(shown);
        for (var i = layers.length - 1; i >= 0; i--) {
            if (!/삭제/.test(layers[i].innerText || '')) continue;
            var btn = Array.from(layers[i].querySelectorAll('button, a, [role=button], input[type=button]')).find(function(e){
                return shown(e) && /^(확인|삭제|예|삭제하기)$/.test(txt(e));
            });
            if (btn) { btn.click(); return true; }
        }
        return false;
        """
        end = time.time() + timeout
        quiet = 0
        while time.time() < end and quiet < 3:
            # 알림창이 떠 있을 때 스크립트를 실행하면 '취소'로 닫히므로 알림창을 항상 먼저 확인
            try:
                WebDriverWait(self.driver, 1).until(EC.alert_is_present())
                alert = self.driver.switch_to.alert
                texts.append((alert.text or "").strip())
                alert.accept()
                quiet = 0
                continue
            except Exception:
                pass
            try:
                clicked = self.driver.execute_script(js)
            except Exception:
                clicked = False
            quiet = 0 if clicked else quiet + 1
        if texts:
            print(f"삭제 확인창: {' / '.join(texts)}")
        return texts

    def _delete_listed_posts(self, cafe_url):
        """'내가 쓴 게시글' 목록에서 전체 선택 후 삭제를 글이 없어질 때까지 반복.
        목록이 비었음을 확인하면 True, 아니면 False"""
        deleted, prev, stuck = set(), None, 0
        for _ in range(30): # 한 페이지씩 지우므로 여러 번 반복
            if not self._open_my_posts(cafe_url):
                problem = self.cafe_access_problem(timeout=0)
                self._delete_fail(self.CAFE_ACCESS_TEXT.get(problem, "카페 화면에 '내가 쓴 게시글' 메뉴가 보이지 않음 (카페 가입 상태를 확인해주세요)"))
                return False
            data = self._read_my_list()
            if data is None:
                self._delete_fail("'내가 쓴 게시글' 목록을 읽지 못함")
                return False
            ids = set(data['ids'])
            if prev is not None:
                deleted |= prev - ids
                self.last_delete_count = len(deleted)
                # 삭제가 목록에 늦게 반영될 수 있어, 하나도 줄지 않은 것이 두 번 이어질 때만 실패로 봄
                stuck = stuck + 1 if prev <= ids else 0
                if stuck >= 2:
                    self._delete_fail(f"삭제를 눌렀지만 글 {len(prev & ids)}개가 그대로 남아 있음")
                    return False
            if not ids:
                print(f"'작성하신 게시글이 없습니다' 확인 완료 (삭제 {len(deleted)}개)")
                return True

            # 전체선택 -> 실제로 모두 선택됐는지 확인 -> 안 된 줄만 하나씩 선택
            self.driver.execute_script(self._JS_CHECK_ALL)
            time.sleep(0.7)
            state = self.driver.execute_script(self._JS_MY_LIST)
            if state['checked'] < len(state['ids']):
                self.driver.execute_script(self._JS_CHECK_REST)
                time.sleep(0.7)
                state = self.driver.execute_script(self._JS_MY_LIST)
            if not state['ids'] or state['checked'] < len(state['ids']):
                self._delete_fail(f"삭제할 글이 선택되지 않음 ({state['checked']}/{len(state['ids'])}개 선택)")
                return False
            btn = self.driver.execute_script(self._JS_SHOWN + r"""
            return Array.from(document.querySelectorAll('a, button, [role=button], input[type=button]')).filter(function(e){
                return shown(e) && /^(삭제|선택삭제)$/.test(txt(e));
            })[0] || null;
            """)
            if not btn:
                self._delete_fail("목록에서 '삭제' 버튼을 찾지 못함")
                return False
            print(f"내가 쓴 게시글 {len(state['ids'])}개를 전체선택해 한꺼번에 삭제합니다.")
            try:
                btn.click()
            except Exception: # 떠 있는 배너 등에 가려 클릭이 안 되면 화면 가운데로 옮겨 다시 누름
                self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", btn)
                time.sleep(0.5)
                btn.click()
            self._confirm_delete()
            time.sleep(2)
            prev = ids
        self._delete_fail("글이 너무 많아 다 지우지 못함")
        return False

    def _article_state(self, url):
        """글 주소를 열어 상태 확인: 'gone'(이미 없음) / 'mine'(삭제 버튼 있음) / 'unknown'. 'mine'이면 버튼도 반환"""
        gone = r"삭제되었거나|삭제된\s*게시글|존재하지\s*않|없는\s*게시글"
        import re
        alerts = self._safe_get(url)
        if any(re.search(gone, t) for t in alerts):
            return 'gone', None
        js = self._JS_SHOWN + r"""
        var btn = Array.from(document.querySelectorAll('a, button, [role=button]')).find(function(e){
            return shown(e) && txt(e) === '삭제' && !e.closest('[class*="comment" i]');
        }) || null;
        var article = document.querySelector('.se-viewer, .ArticleContentBox, .article_viewer, [class*="ArticleContent"]');
        return {btn: btn, article: !!article, text: article ? '' : (document.body ? document.body.innerText : '').slice(0, 3000)};
        """
        end = time.time() + 8
        while time.time() < end:
            for _ in self._each_context():
                try:
                    r = self.driver.execute_script(js)
                except Exception:
                    continue
                if r['article'] and r['btn']:
                    return 'mine', r['btn']
                if re.search(gone, r['text']):
                    return 'gone', None
            time.sleep(1)
        return 'unknown', None

    def _delete_by_urls(self, urls):
        """작업로그에 남은 글 주소를 하나씩 열어 삭제. 모두 없어진 것을 확인하면 True"""
        left = []
        for url in urls:
            try:
                state, btn = self._article_state(url)
                if state == 'mine':
                    btn.click()
                    self._confirm_delete()
                    time.sleep(2)
                    state, _ = self._article_state(url)
                    if state == 'gone':
                        self.last_delete_count += 1
                        print(f"기존 글 삭제: {url}")
                if state != 'gone':
                    left.append(url)
            except Exception as e:
                print(f"글 삭제 중 오류 ({url}): {e}")
                left.append(url)
        if left:
            self._delete_fail(f"지우지 못한 글 {len(left)}개: {', '.join(left[:3])}")
        return not left

    def delete_all_my_posts(self, cafe_url, known_urls=None):
        """이 카페에 내가 쓴 글을 모두 삭제하고, 실제로 없어졌는지 확인.
        목록에서 지우지 못하면 known_urls(작업로그에 남은 예전 글 주소)를 하나씩 열어 삭제.
        지울 글이 없거나 삭제를 확인했으면 True, 아니면 False (사유: last_delete_error)"""
        self.last_delete_error = ""
        self.last_delete_count = 0
        ok = False
        for attempt in range(2): # 화면이 늦게 뜨는 등 일시적인 실패면 처음부터 한 번 더
            try:
                ok = self._delete_listed_posts(cafe_url)
            except Exception as e:
                self._delete_fail(f"목록 삭제 중 오류: {(str(e).splitlines() or [''])[0][:120]}")
            if ok:
                self.last_delete_error = ""
                break
            if attempt == 0:
                print("이전 글 삭제를 처음부터 한 번 더 시도합니다.")
                time.sleep(3)
        list_error = self.last_delete_error
        if ok and not self.last_delete_count and known_urls:
            # 목록이 비어 보여도 작업로그의 최근 글이 정말 없는지 확인 (남아 있으면 아래에서 하나씩 삭제)
            try:
                ok = not any(self._article_state(u)[0] == 'mine' for u in known_urls[:2])
            except Exception as e:
                print(f"예전 글 확인 중 오류 (무시됨): {e}")
        if not ok and known_urls:
            print(f"목록에서 한꺼번에 지우지 못해 작업로그의 예전 글 {len(known_urls)}개를 하나씩 삭제합니다. (이유: {list_error or '목록은 비어 있는데 예전 글이 남아 있음'})")
            ok = self._delete_by_urls(known_urls)
            if ok:
                self.last_delete_error = ""
            elif list_error: # 목록에서 실패한 이유와 글 주소로 실패한 이유를 모두 알림
                self.last_delete_error = f"{list_error} / {self.last_delete_error}"
        try:
            self.driver.switch_to.default_content()
        except Exception:
            pass
        return ok

    def write_post(self, title, content_list):
        """글쓰기 실행 (공개설정: 전체공개 추가)
        content_list: [{'type': 'text'|'image', 'value': '...'}, ...] 순서대로 작성
        """
        assert self.driver is not None
        self.last_write_error = ""
        self.last_write_error_permanent = False
        try:
            # 등급이 모자라 게시판 대신 '○○ 등급이 되시면 ... 가능한 게시판 입니다' 안내가 뜬 경우
            # (글쓰기 버튼 대신 다른 글쓰기 링크를 눌러 '제목 입력란이 열리지 않음'으로 잘못 기록되던 것)
            grade_msg = self._grade_block_message()
            if grade_msg:
                self.last_write_error_permanent = True
                return self._write_fail(grade_msg)

            # 글쓰기 버튼 찾기 및 클릭 (Retry Logic)
            for attempt in range(3):
                try:
                    btn = None
                    
                    # 다양한 요소를 순차적으로 탐색하여 가장 신뢰성 높은 글쓰기 버튼 찾기
                    locators = [
                        # 1. BaseButton__txt 클래스를 가진 span을 자식으로 둔 a 태그 (가장 매칭률 높음)
                        (By.XPATH, "//a[contains(@class, 'BaseButton') and .//span[contains(@class, 'BaseButton__txt') and contains(text(), '글쓰기')]]"),
                        # 2. BaseButton__txt 클래스 span을 품은 일반 a 태그
                        (By.XPATH, "//span[contains(@class, 'BaseButton__txt') and contains(text(), '글쓰기')]/ancestor::a"),
                        # 3. BaseButton 클래스이면서 텍스트로 글쓰기를 포함하는 a 태그
                        (By.XPATH, "//a[contains(@class, 'BaseButton') and contains(., '글쓰기')]"),
                        # 4. CSS 셀렉터
                        (By.CSS_SELECTOR, "a.BaseButtonLink.BaseButton--skinGreen"),
                        # 5. 기존 ID 백업
                        (By.ID, "writeFormBtn"),
                        # 6. 일반 a 태그 내 글쓰기 텍스트 포함 (contains(., ...) 사용으로 하위 span 텍스트도 인식)
                        (By.XPATH, "//a[contains(., '글쓰기')]"),
                        # 7. 만약 a 태그 바깥이나 단순 span/button 형태인 경우 직접 선택
                        (By.XPATH, "//span[contains(@class, 'BaseButton__txt') and contains(text(), '글쓰기')]"),
                        (By.XPATH, "//*[contains(text(), '글쓰기')]")
                    ]
                    
                    # 1단계: default_content (최상위, 새로운 프레임리스 레이아웃)에서 먼저 탐색
                    print(f"[{attempt+1}차 시도] 최상위 컨텍스트에서 글쓰기 버튼 탐색 중...")
                    self.driver.switch_to.default_content()
                    for by, val in locators:
                        try:
                            btn = WebDriverWait(self.driver, 1.5).until(
                                EC.presence_of_element_located((by, val))
                            )
                            if btn:
                                print(f"최상위 컨텍스트에서 글쓰기 버튼을 찾았습니다: {val}")
                                break
                        except:
                            continue
                    
                    # 2단계: 최상위에서 못 찾았다면 기존 cafe_main iframe 안에서 탐색
                    if not btn:
                        try:
                            print(f"[{attempt+1}차 시도] cafe_main 프레임 내부에서 글쓰기 버튼 탐색 중...")
                            self.driver.switch_to.default_content()
                            self.driver.switch_to.frame("cafe_main")
                            for by, val in locators:
                                try:
                                    btn = WebDriverWait(self.driver, 1.5).until(
                                        EC.presence_of_element_located((by, val))
                                    )
                                    if btn:
                                        print(f"cafe_main 프레임 내부에서 글쓰기 버튼을 찾았습니다: {val}")
                                        break
                                except:
                                    continue
                        except Exception as frame_err:
                            print(f"cafe_main 프레임 전환 실패 또는 검색 오류: {frame_err}")
                            
                    if btn:
                        href = None
                        try:
                            href = btn.get_attribute("href")
                        except Exception as href_err:
                            print(f"href 속성 획득 실패: {href_err}")
                        
                        if href and "javascript" not in href and href != "#":
                            self.driver.switch_to.default_content() # 최상위로 빠져나옴
                            print(f"새 창을 띄우지 않고 글쓰기 페이지로 직접 이동합니다: {href}")
                            self.driver.get(href)
                        else:
                            print("href가 없거나 올바르지 않으므로 target='_blank' 속성 제거 후 일반 클릭을 시도합니다.")
                            try:
                                self.driver.execute_script("arguments[0].removeAttribute('target');", btn)
                            except: pass
                            try:
                                btn.click()
                            except Exception as click_err:
                                print(f"일반 클릭 실패, JS 클릭 시도: {click_err}")
                                try:
                                    self.driver.execute_script("arguments[0].click();", btn)
                                except Exception as js_err:
                                    print(f"JS 클릭도 실패했습니다: {js_err}")
                                    if attempt == 2:
                                        return self._write_fail("글쓰기 버튼 클릭 실패")
                        
                        time.sleep(5) # 페이지 이동 대기
                        break # 성공 시 루프 탈출
                        
                    else:
                        print(f"글쓰기 버튼을 찾을 수 없습니다. (시도 {attempt+1}/3)")
                        if attempt == 2:
                            problem = self.cafe_access_problem(timeout=0)
                            if problem:
                                self.last_write_error_permanent = problem != "logged_out"
                                return self._write_fail(self.CAFE_ACCESS_TEXT[problem])
                            return self._write_fail("게시판에 글쓰기 버튼이 없음 (글쓰기 권한/등급 또는 페이지 로딩 확인)")
                        time.sleep(2)
                        
                except Exception as e:
                    print(f"글쓰기 버튼 클릭 프로세스 중 에러 (시도 {attempt+1}/3): {e}")
                    if attempt == 2:
                        return self._write_fail(f"글쓰기 버튼 처리 중 에러: {str(e).splitlines()[0][:80]}")
                    time.sleep(2)
            
            # 스마트에디터 로딩 대기 (최대 약 25초 동안 반복 확인)
            # - 네이버가 띄우는 브라우저 알림창(글쓰기 권한 없음/등급 부족/작성 중인 글 등)을 읽어서 기록
            # - 글쓰기 버튼이 새 탭으로 열렸으면 그 탭으로 이동
            # - 로그인 화면으로 튕겼으면 바로 중단
            title_area = None
            seen_alerts = []
            title_sel = "textarea.textarea_input, .ArticleWritingTitle textarea"
            print("제목 입력란(에디터) 로딩을 기다립니다...")
            deadline = time.time() + 25
            while time.time() < deadline and not title_area:
                seen_alerts += self._take_alerts()
                try:
                    handles = self.driver.window_handles
                    if handles and self.driver.current_window_handle != handles[-1]:
                        print("-> 글쓰기 화면이 새 탭으로 열려 해당 탭으로 이동합니다.")
                        self.driver.switch_to.window(handles[-1])
                except Exception as e:
                    seen_alerts += self._alert_text_from(e)
                for frame in (None, "cafe_main"):
                    try:
                        self.driver.switch_to.default_content()
                        if frame:
                            self.driver.switch_to.frame(frame)
                        found = self.driver.find_elements(By.CSS_SELECTOR, title_sel)
                        if found:
                            title_area = found[0]
                            break
                    except Exception as e:
                        seen_alerts += self._alert_text_from(e)
                if title_area:
                    break
                try:
                    if "nid.naver.com" in self.driver.current_url:
                        break
                except Exception as e:
                    seen_alerts += self._alert_text_from(e)
                time.sleep(1)
            if title_area:
                print(f"제목 입력란을 찾았습니다.{' (알림창: ' + ' / '.join(seen_alerts) + ')' if seen_alerts else ''}")

            if title_area:
                try:
                    title_area.click()
                    title_area.clear() # 기존 텍스트(예: "제목을 입력해 주세요.")가 남아있을 수 있으므로 클리어
                    
                    # 이모지(BMP 외부 문자) 등 send_keys()가 미지원하는 문자열을 위해 클립보드 붙여넣기 사용
                    self._paste_text(title)
                    time.sleep(1)
                except Exception as e:
                    print(f"제목 입력 (클립보드 붙여넣기) 실패: {e}")
            else:
                print("제목 검색 1, 2차 모두 실패. 구버전 에디터(subject)로 시도합니다.")
                try:
                    self.driver.switch_to.default_content()
                    try:
                        self.driver.switch_to.frame("cafe_main")
                    except: pass
                    title_input = self.driver.find_element(By.ID, "subject")
                    title_input.click()
                    self._paste_text(title)
                except Exception as e:
                    print(f"구버전 제목란도 찾을 수 없습니다: {e}")
                    seen_alerts += self._alert_text_from(e) + self._take_alerts()
                    try:
                        cur_url = self.driver.current_url
                    except Exception:
                        cur_url = ""
                    grade_msg = self._grade_block_message()
                    if grade_msg:
                        self.last_write_error_permanent = True
                        return self._write_fail(grade_msg)
                    if seen_alerts:
                        detail = "알림창: " + " / ".join(dict.fromkeys(seen_alerts))
                    elif "nid.naver.com" in cur_url:
                        detail = "로그인 화면으로 이동됨 (로그인 풀림)"
                    else:
                        msg = self._visible_messages()
                        where = "게시판 목록에 머무름" if cur_url and "write" not in cur_url.lower() else "글쓰기 주소이나 에디터 미표시"
                        detail = f"화면 메시지: {msg}" if msg else f"{where}, 주소: {cur_url[:80]}"
                    return self._write_fail(f"글쓰기 화면(제목 입력란)이 열리지 않음 - {detail}")

            time.sleep(1)

            # 본문 작성 (Content List 순서대로)
            
            # 본문 작성 (Content List 순서대로)
            
            # 본문 작성 (Content List 순서대로)
            
            # 중요: 본문 영역 포커스 (제목 -> 본문 이동)
            print("본문 포커스 시도...")
            try:
                # 1. 사용자가 제안한 특정 텍스트 섹션 클래스를 먼저 직접 클릭 시도 (광고/공지사항 건너뛰기)
                try:
                    editor_area = self.driver.find_element(By.CSS_SELECTOR, "div.se-section.se-section-text")
                    editor_area.click()
                    print("-> div.se-section.se-section-text 클릭 성공")
                except:
                    print("-> div.se-section.se-section-text 찾기 일차 실패, 넓은 범위로 재시도합니다.")
                    try:
                        # Fallback 1: 기존 .se-components-wrap 등 타겟팅
                        editor_area = self.driver.find_element(By.CSS_SELECTOR, "article.se-components-wrap, .se-main-container")
                        editor_area.click()
                        print("-> article.se-components-wrap 또는 .se-main-container 클릭 성공")
                    except:
                        print("-> 본문 요소 찾아 클릭 실패. 탭 키로 이동 백업 실행합니다.")
                        # Fallback 2: 탭 키를 이용해 이동 (1번 탭은 공지사항에 걸릴 수 있으므로 2연속 탭 시도 - 상황에 따라)
                        webdriver.ActionChains(self.driver).send_keys(Keys.TAB).send_keys(Keys.TAB).perform()
                        
                time.sleep(1)
                
                # 2. 기존 내용이 있을 수 있으므로 끝으로 이동 (Control + End)
                webdriver.ActionChains(self.driver).key_down(Keys.CONTROL).send_keys(Keys.END).key_up(Keys.CONTROL).perform()
                print("-> 에디터(본문) 진입 및 끝으로 커서 이동 시도")
                
            except Exception as e:
                print(f"본문 포커스 설정 에러: {e}")
                
            time.sleep(1)

            # 이미지 업로드 로직 개선 (전역 재귀 검색 + JS unhide)
            def find_and_upload_image_global(driver, file_path, current_depth=0):
                if current_depth > 3: # 깊이 제한
                    return False
                
                # 1. 현재 프레임에서 input 찾기
                try:
                    inputs = driver.find_elements(By.CSS_SELECTOR, "input[type='file']")
                    if inputs:
                        print(f"-> [Depth {current_depth}] file input {len(inputs)}개 발견. 시도 중...")
                        for idx, inp in enumerate(inputs):
                            try:
                                # JS로 강제 unhide (필수)
                                driver.execute_script("arguments[0].style.display = 'block';", inp)
                                inp.send_keys(file_path)
                                print(f"-> input #{idx}에 send_keys 성공")
                                return True
                            except Exception as e:
                                print(f"-> input #{idx} 실패: {e}")
                                continue
                except:
                    pass

                # 2. iframe 순회 (element 기반)
                try:
                    iframes = driver.find_elements(By.TAG_NAME, "iframe")
                    for i, frame in enumerate(iframes):
                        try:
                            # frame element로 스위치
                            driver.switch_to.frame(frame)
                            if find_and_upload_image_global(driver, file_path, current_depth + 1):
                                return True
                            driver.switch_to.parent_frame()
                        except:
                            driver.switch_to.parent_frame()
                except:
                    pass
                
                return False

            # 메인 윈도우 핸들 저장
            main_window_handle = self.driver.current_window_handle
            
            # SmartEditor ONE 툴바 버튼 찾기용 (이미지)
            toolbar_btn_selector = "button.se-image-toolbar-button"

            prev_type = None # [추가] 이전 컨텐츠 타입 추적

            for i, content in enumerate(content_list):
                ctype = content['type']
                cval = content['value']
                
                if ctype == 'text':
                    # [수정] 텍스트 입력 로직 개선 (한 줄씩 입력 + 엔터)
                    # cval은 이제 줄바꿈이 보존된 상태로 옴 (`_parse_advanced_text` 수정됨)
                    
                    if not cval:
                        continue

                    # [제거] 매 텍스트마다 윈도우/프레임 전환하는 오작동 로직 제거
                    # 이미지 업로드 등에서 프레임이 꼬였을 때만 복구하도록 수정
                    try:
                        # 현재 윈도우가 에디터 윈도우인지 확인 (새창 모드 대응)
                        if self.driver.current_window_handle != main_window_handle:
                             self.driver.switch_to.window(main_window_handle)
                    except:
                        pass

                    # [추가] 이전 컨텐츠가 이미지거나 텍스트였다면, 구분용 줄바꿈(엔터) 입력
                    # 사용자 요청: "수술후 문구 쓴다음에 엔터하고 본문을 쓰면 되는거잖아" -> "엔터 말고 \n으로"
                    # [수정] 이미지는 자동으로 줄바꿈이 될 수 있으므로, 텍스트->텍스트 전환 시에만 줄바꿈 추가
                    if prev_type == 'text':
                        print(f"-> 컨텐츠 구분 줄바꿈 추가 (Previous: {prev_type})")
                        webdriver.ActionChains(self.driver).send_keys('\n').perform()
                        time.sleep(0.1)

                    # 줄바꿈 기준으로 분리
                    lines = cval.split('\n')
                    
                    for line in lines:
                        # 빈 줄 처리
                        if not line.strip():
                            # 엔터 입력 -> \n 입력
                            webdriver.ActionChains(self.driver).send_keys('\n').perform()
                            time.sleep(0.05)
                            continue
                            
                        # 내용 입력
                        self._clip_copy(line)
                        webdriver.ActionChains(self.driver).key_down(Keys.CONTROL).send_keys('v').key_up(Keys.CONTROL).perform()
                        
                        # 붙여넣기 후 엔터 (줄바꿈) -> \n
                        webdriver.ActionChains(self.driver).send_keys('\n').perform()
                        time.sleep(0.05)
                        
                    print("-> 텍스트 입력 완료 (Line-by-Line)")

                elif ctype == 'image':
                    if not os.path.exists(cval):
                        print(f"-> [오류] 이미지 파일이 존재하지 않음: {cval}")
                        continue
                        
                    print(f"-> 이미지 업로드 시도 (클립보드): {cval}")
                    
                    # [수정] 클립보드 복사 & 프로그래머틱 붙여넣기 (PyAutoGUI 제거)
                    try:
                        # 1. 포커스 확보 (혹시 본문이 아닐 경우 대비)
                        self.driver.switch_to.window(main_window_handle)
                        try:
                            self.driver.switch_to.frame("cafe_main")
                            body_container = self.driver.find_element(By.CSS_SELECTOR, "article.se-components-wrap")
                            body_container.click()
                        except:
                            pass
                            
                        # 2. 클립보드에 이미지(파일) 복사 후 붙여넣기
                        self._paste_image_from_clipboard(cval)
                        print(f"-> 이미지 붙여넣기 완료: {cval}")
                        
                        # 엔터 입력 (이미지 뒤 줄바꿈) -> 제거 (텍스트 입력 시 처리하거나, 자동 줄바꿈)
                        # webdriver.ActionChains(self.driver).send_keys('\n').perform()
                        # time.sleep(0.5)
                            
                    except Exception as e:
                        print(f"-> 이미지 업로드(붙여넣기) 실패: {e}")

                    # 대기
                    time.sleep(1)

                prev_type = ctype # [추가] 현재 타입 저장
            time.sleep(0.2)

            # 이미지 업로드가 끝나기 전에 등록을 누르면 글이 안 올라가므로, 붙여넣은 이미지가 에디터에 다 올라올 때까지 대기 (최대 30초)
            expected_imgs = sum(1 for c in content_list if c['type'] == 'image' and os.path.exists(c['value']))
            if expected_imgs:
                cnt = 0
                for _ in range(30):
                    cnt = self._editor_image_count()
                    if cnt >= expected_imgs:
                        break
                    time.sleep(1)
                print(f"-> 에디터 이미지 확인: {cnt}/{expected_imgs}개")
                if cnt < expected_imgs:
                    print("-> [경고] 이미지가 다 올라오지 않았지만 등록을 진행합니다.")
                time.sleep(2) # 마지막 이미지 처리 여유
            
            # 6. 등록 버튼 클릭 전 '전체공개' 설정
            # cafe_main 프레임 확보
            try:
                self.driver.switch_to.window(main_window_handle)
                try:
                    self.driver.switch_to.frame("cafe_main")
                except:
                    pass
            except:
                pass

            print("전체공개 설정 시도...")
            try:
                # 1. 펼치기 버튼 확인 (JS 클릭 시도)
                try:
                    btn_open = WebDriverWait(self.driver, 2).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, "div.open_set .btn_open_set"))
                    )
                    self.driver.execute_script("arguments[0].click();", btn_open)
                    time.sleep(0.2)
                except:
                    # 없으면 패스 (이미 열려있거나)
                    pass 
                
                # 2. 전체공개 라벨 클릭 (다양한 선택자 시도)
                locators_all = [
                    (By.CSS_SELECTOR, "label[for='all']"),
                    (By.XPATH, "//label[contains(text(), '전체공개')]"),
                    (By.XPATH, "//span[contains(text(), '전체공개')]"),
                    (By.XPATH, "//button[contains(text(), '전체공개')]")
                ]
                
                all_clicked = False
                for by, val in locators_all:
                    try:
                        all_label = WebDriverWait(self.driver, 1).until(
                            EC.presence_of_element_located((by, val))
                        )
                        self.driver.execute_script("arguments[0].click();", all_label)
                        print(f"-> 전체공개({val}) 클릭 성공 (JS)")
                        all_clicked = True
                        break
                    except:
                        pass
                
                if not all_clicked:
                    print("-> 전체공개 설정을 찾지 못했습니다.")
            except Exception as e:
                print(f"-> 전체공개 설정 실패: {e}") 

            # 등록 버튼 클릭
            alert_texts = [] # 등록 후 뜬 알림 문구 (실패 사유 확인용)
            print("등록 버튼 클릭 시도...")
            try:
                # 사용자 지정: a class='BaseButton BaseButton--skinGreen size_default'
                pub_btn = WebDriverWait(self.driver, 3).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "a.BaseButton--skinGreen"))
                )
                
                # 화면에 보이도록 스크롤
                self.driver.execute_script("arguments[0].scrollIntoView(true);", pub_btn)
                time.sleep(0.5)
                
                # JS 클릭 (가장 확실)
                self.driver.execute_script("arguments[0].click();", pub_btn)
                print("-> 등록 버튼(BaseButton--skinGreen) 클릭 성공 (JS)")
                
                # 등록 후 모달/Alert 처리 (예: "이 글은 전체공개로 설정되어 있어요...")
                time.sleep(1)
                try:
                    # 1. Native Alert 처리
                    WebDriverWait(self.driver, 1).until(EC.alert_is_present())
                    alert = self.driver.switch_to.alert
                    alert_texts.append(alert.text)
                    alert.accept()
                    print(f"-> 네이티브 Alert 확인 클릭: {alert_texts[-1]}")
                    time.sleep(1)
                except:
                    # 2. Custom Modal (DOM 엘리먼트) 처리
                    try:
                        modal_clicked = False
                        for _ in range(5):
                            confirm_btns = self.driver.find_elements(By.XPATH, "//button[contains(., '확인')] | //a[contains(., '확인')] | //*[contains(@class, 'layer') or contains(@class, 'modal') or contains(@class, 'popup')]//button[contains(., '확인')] | //*[contains(@class, 'BaseButton') and contains(., '확인')]")
                            for c_btn in confirm_btns:
                                if c_btn.is_displayed():
                                    self.driver.execute_script("arguments[0].click();", c_btn)
                                    print("-> 전체공개 확인 모달 '확인' 버튼 클릭 성공")
                                    modal_clicked = True
                                    break
                            if modal_clicked:
                                break
                            time.sleep(1)
                        if not modal_clicked:
                            print("-> 추가 모달 없음 (정상 진행)")
                    except Exception as modal_e:
                        print("-> 모달 처리 중 에러 발생 (무시)")
                
                # 등록 후 처리 대기
                time.sleep(2)
                
            except Exception as e:
                print(f"-> 등록 버튼 처리 중 에러: {e}")
                
                # 백업: 기존 방식
                try:
                    print("-> 백업 등록 버튼 시도")
                    btn = self.driver.find_element(By.XPATH, "//button[contains(text(), '등록')]")
                    btn.click()
                    
                    time.sleep(1)
                    try:
                        modal_clicked = False
                        for _ in range(5):
                            confirm_btns = self.driver.find_elements(By.XPATH, "//button[contains(., '확인')] | //a[contains(., '확인')]")
                            for c_btn in confirm_btns:
                                if c_btn.is_displayed():
                                    self.driver.execute_script("arguments[0].click();", c_btn)
                                    print("-> (백업) 전체공개 확인 모달 '확인' 버튼 클릭 성공")
                                    modal_clicked = True
                                    break
                            if modal_clicked:
                                break
                            time.sleep(1)
                    except:
                        pass
                except:
                    return self._write_fail("등록 버튼을 찾지 못함")

            # 등록 완료 후 URL 가져오기


            time.sleep(3)
            
            # 등록 완료 후 URL 변경 대기 (write 주소에서 빠져나오는지 확인)
            print("페이지 이동(업로드 완료) 대기 중...")
            # (네이버가 느린 시간대엔 10초로 부족해, 올라가는 중인데 실패로 처리되던 문제 → 최대 30초, 중간에 뜬 알림은 읽고 닫음)
            moved = False
            for _ in range(60):
                try:
                    if "write" not in self.driver.current_url.lower():
                        moved = True
                        break
                except Exception:
                    try:
                        alert = self.driver.switch_to.alert
                        alert_texts.append(alert.text)
                        print(f"-> 등록 후 Alert: {alert.text}")
                        alert.accept()
                    except Exception:
                        pass
                time.sleep(0.5)
            if not moved:
                print("-> [경고] 30초 대기 후에도 URL이 변경되지 않았습니다. 업로드가 지연되거나 실패했을 수 있습니다.")

            final_url = self.driver.current_url
            
            # 7. URL 복사 버튼 클릭 시도 (Clean URL)
            print("URL 복사 버튼 찾기 시도...")
            try:
                # 등록 후 프레임이 새로고침되거나 빠져나올 수 있으므로 다시 명시적으로 진입
                self.driver.switch_to.default_content()
                try:
                    WebDriverWait(self.driver, 5).until(
                        EC.frame_to_be_available_and_switch_to_it((By.ID, "cafe_main"))
                    )
                except:
                    pass
                
                # 복사 전 클립보드 비우기
                pyperclip.copy("")
                
                # a 태그에 button_url 클래스 우선
                copy_btn = None
                try:
                    copy_btn = WebDriverWait(self.driver, 5).until(
                        EC.element_to_be_clickable((By.CSS_SELECTOR, "a.button_url"))
                    )
                except:
                    # 혹시 button 태그일 수도 있음
                    try:
                        copy_btn = WebDriverWait(self.driver, 2).until(
                            EC.element_to_be_clickable((By.CSS_SELECTOR, ".button_url"))
                        )
                    except:
                        pass
                
                if copy_btn:
                    # 복사 전 클립보드 비우기 (방심 차원)
                    pyperclip.copy("") 
                    
                    try:
                        copy_btn.click()
                    except:
                        self.driver.execute_script("arguments[0].click();", copy_btn)

                    print("-> URL 복사 버튼 클릭 완료")
                    time.sleep(2) # 클립보드 대기
                    
                    post_url = pyperclip.paste().strip()
                    
                    # 재시도 로직
                    if not post_url or "naver.me" not in post_url:
                        print("-> 클립보드 단축 URL 추출 지연/실패. 재시도 중...")
                        try:
                            copy_btn.click()
                        except:
                            self.driver.execute_script("arguments[0].click();", copy_btn)
                        time.sleep(2)
                        post_url = pyperclip.paste().strip()
                    
                    # 결과 확인
                    if not post_url or "http" not in post_url:
                        print("-> 경고: 클립보드에서 유효한 URL을 가져오지 못했습니다. 기존 주소창 URL을 사용합니다.")
                    else:
                        print(f"-> 최종 게시글 URL 확인: {post_url}")
                        final_url = post_url
                else:
                    print("-> URL 복사 버튼을 찾을 수 없습니다.")
                    
            except Exception as e:
                print(f"URL 복사 로직 에러 (기존 URL 사용): {e}")

            # 최종적으로 구한 URL이 여전히 글쓰기(write) 페이지라면 실패로 간주
            if "write" in final_url.lower():
                print(f"-> [오류] 게시글 업로드 실패 (URL이 글쓰기 주소에 머물러 있음): {final_url}")
                detail = " / ".join(t for t in alert_texts if t) or self._visible_messages()
                return self._write_fail("등록을 눌렀지만 글이 올라가지 않음" + (f" - 화면 메시지: {detail}" if detail else " (화면 메시지 없음)"))

            return final_url


        except Exception as e:
            print(f"글쓰기 중 에러 발생: {e}")
            return self._write_fail(f"글쓰기 중 에러: {str(e).splitlines()[0][:100]}")

    def find_images(self, folder_path, keyword, stage=None, stage_name=None):
        """폴더 내에서 키워드(전/후)가 포함된 이미지 파일 찾기
        stage(1, 2...) 또는 stage_name(2주, 1달...)이 포함된 파일 우선 검색
        단, 다른 StageName이 포함된 파일은 제외 (Strict Mode)
        """
        if not os.path.exists(folder_path):
            print(f"폴더가 존재하지 않습니다: {folder_path}")
            return []
            
        extensions = ['*.jpg', '*.jpeg', '*.png', '*.gif']
        images = []
        
        # 알려진 스테이지 이름 목록 (제외용)
        known_stages = ["1주", "2주", "3주", "4주", "1달", "한달", "2달", "두달", "3달", "세달", "6개월", "1년"]
        
        # 검색 패턴 설정
        search_patterns = []
        
        # 1. 정석 패턴: [Stage]*키워드
        if stage:
            # literal brackets matching for glob
            safe_stage_pat = f"[[]{stage}[]]" 
            search_patterns.append(f"{safe_stage_pat}*{keyword}*")
            
        # 2. Stage Name 패턴: *StageName* (키워드가 '후'일 때)
        if keyword == "후" and stage_name:
             search_patterns.append(f"*{stage_name}*")
             
        # 3. 일반 패턴: *키워드*
        search_patterns.append(f"*{keyword}*")

        found_files = set()
        
        for pat in search_patterns:
            for ext in extensions:
                full_pattern = os.path.join(folder_path, f"{pat}{ext[1:]}")
                matched = glob.glob(full_pattern)
                for f in matched:
                    # [수정] Strict Filtering
                    fname = os.path.basename(f)
                    
                    # 현재 찾는 stage_name이 포함되어 있으면 최우선 (통과)
                    if stage_name and stage_name in fname:
                        found_files.add(f)
                        continue
                        
                    # 다른 스테이지 이름이 포함되어 있는지 확인
                    is_other_stage = False
                    for ks in known_stages:
                        if stage_name and ks == stage_name: continue # 현재 스테이지면 통과
                        if ks in fname:
                            is_other_stage = True
                            break
                    
                    if not is_other_stage:
                        found_files.add(f)
        
        # 정렬하여 리스트 반환
        return sorted(list(found_files))

    def load_text_from_folder(self, folder_path, stage=None, stage_name=None):
        """폴더에서 텍스트 파일 읽기 (첫줄=제목, 나머지=본문)
        우선순위:
        1. [Stage]*.txt
        2. StageName.txt (예: 2주.txt)
        3. *.txt (아무거나) -> 단, 다른 StageName이 포함된 파일은 제외
        """
        if not os.path.exists(folder_path):
            print(f"폴더가 존재하지 않습니다: {folder_path}")
            return None, None, False
            
        # 알려진 스테이지 이름 목록 (제외용)
        # sheet_manager에서 가져오면 좋겠지만, 여기서 하드코딩하거나 전달받아야 함.
        # 일단 일반적인 주기 이름들 정의
        known_stages = ["1주", "2주", "3주", "4주", "1달", "한달", "2달", "두달", "3달", "세달", "6개월", "1년"]
        
        target_file = None
        
        # 0. 공통 필터링 함수
        def is_valid_file(fpath, current_stage_name):
            fname = os.path.basename(fpath)
            # 현재 스테이지 이름이 포함되어 있으면 무조건 통과
            if current_stage_name and current_stage_name in fname:
                return True
                
            # 다른 스테이지 이름이 포함되어 있으면 탈락
            curr_base = current_stage_name.replace("차", "") if current_stage_name else ""
            for ks in known_stages:
                ks_base = ks.replace("차", "")
                if curr_base and ks_base == curr_base: 
                    continue
                if ks in fname:
                    return False
            return True

        # 1. Stage Name 패턴 (예: 4주.txt) - 최우선 순위
        if stage_name:
            curr_pat = f"*{stage_name}*.txt"
            files = glob.glob(os.path.join(folder_path, curr_pat))
            if files:
                # 필터링 적용 (혹시 모르니)
                for f in files:
                    if is_valid_file(f, stage_name):
                        target_file = f
                        print(f"DEBUG: Found text file by Stage Name '{stage_name}': {os.path.basename(target_file)}")
                        break

        # 2. [Stage] 패턴 (예: [2]*.txt)
        # glob에서 [ ]는 문자셋이므로, literal [ ]를 매칭하려면 escaping 필요
        # [2] -> [[]2[]]
        if not target_file and stage:
            # literal brackets matching for glob
            safe_stage_pat = f"[[]{stage}[]]" 
            curr_pat = f"{safe_stage_pat}*.txt"
            files = glob.glob(os.path.join(folder_path, curr_pat))
            
            if files:
                for f in files:
                    # 여기도 필터링 적용 (예: [1]2주.txt 같은 혼종? 혹은 [2]가 2주와 겹칠 일은 없지만 안전하게)
                    if is_valid_file(f, stage_name):
                        target_file = f
                        print(f"DEBUG: Found text file by Stage ID [{stage}]: {os.path.basename(target_file)}")
                        break
                        
        # 3. Fallback: *.txt
        if not target_file:
            files = glob.glob(os.path.join(folder_path, "*.txt"))
            if files:
                # 필터링 및 우선순위 정렬
                valid_files = []
                for f in files:
                     if is_valid_file(f, stage_name):
                         # stage_name 포함된거 우선 (이미 1번에서 찾았겠지만 fallback에서도 챙김)
                         if stage_name and stage_name in os.path.basename(f):
                             valid_files.insert(0, f)
                         else:
                             valid_files.append(f)
                        
                if valid_files:
                    target_file = valid_files[0]
                    print(f"DEBUG: Found text file by Fallback (filtered): {os.path.basename(target_file)}")
                else:
                    print(f"DEBUG: Found text files but all seemed to belong to other stages. Skipping.")

        if not target_file:
            print("DEBUG: No suitable text file found.")
            return None, None, False
            
        try:
            lines = None
            for enc in ['utf-8', 'utf-8-sig', 'cp949', 'utf-16']:
                try:
                    with open(target_file, 'r', encoding=enc) as f:
                        lines = f.readlines()
                    break
                except UnicodeDecodeError:
                    continue

            if lines is None:
                print(f"파일 인코딩 오류 (지원하지 않는 형식): {target_file}")
                return None, None, False
                
            if not lines:
                return None, None, False
                
            title = lines[0].strip()
            
            # 고급 포맷 탐지 (★)
            is_advanced = False
            for line in lines:
                if line.strip().startswith("★"):
                    is_advanced = True
                    break
            
            if is_advanced:
                return self._parse_advanced_text(lines, folder_path, stage, stage_name)
            else:
                # [수정] 본문 원본 유지 (줄바꿈 제거 안함) - write_post에서 처리
                body = "".join(lines[1:])
                return title, body, False
        except Exception as e:
            print(f"파일 읽기 실패 ({target_file}): {e}")
            return None, None, False

    def _parse_advanced_text(self, lines, folder_path, stage, stage_name):
        """★ 구분자를 사용하는 고급 텍스트 포맷 파싱"""
        title = ""
        content_list = []
        
        current_section = None
        current_text = [] 
        
        def flush_section():
            nonlocal title
            # [수정] 줄바꿈 보존: 리스트를 join만 하고, 불필요한 공백만 제거
            # 다만, 섹션의 앞뒤 공백은 제거하되, 내부 줄바꿈은 유지
            text_val = "".join(current_text).strip()
            
            if current_section == "제목":
                title = text_val
            elif current_section in ["전사진", "후사진", "사진"]:
                # 키워드 검색 (전/후)
                if current_section == "전사진": keyword = "전"
                elif current_section == "후사진": keyword = "후"
                else: keyword = "" # 그냥 사진
                
                # 이미지 찾기
                imgs = self.find_images(folder_path, keyword, stage, stage_name)
                for img in imgs:
                    content_list.append({'type': 'image', 'value': img})
                    
            elif text_val:
                # 일반 텍스트 섹션 (본문, 수술전 문구 등)
                content_list.append({'type': 'text', 'value': text_val})
                
        for line in lines:
            stripped = line.strip()
            if stripped.startswith("★"):
                # 이전 섹션 저장
                if current_section is not None:
                    flush_section()
                
                # 새 섹션 시작
                current_section = stripped[1:].strip() 
                current_text = []
            else:
                # [중요] 줄바꿈 문자를 포함해서 저장해야 함.
                # readlines()는 \n을 포함함.
                current_text.append(line)
        
        # 마지막 섹션 저장
        if current_section is not None:
            flush_section()
        
        return title, content_list, True

    def load_simple_text(self, folder_path, keyword, stage=None, stage_name=None):
        """특정 키워드가 포함된 텍스트 파일 내용을 읽어서 반환
        예: '전문구'
        1. [Stage]*전문구*.txt
        2. *전문구*.txt
        3. *StageName*전문구*.txt? (필요시)
        """
        if not os.path.exists(folder_path):
            return None
            
        patterns = []
        if stage:
            patterns.append(f"[{stage}]*{keyword}*.txt")
        
        # 키워드가 포함된 파일
        patterns.append(f"*{keyword}*.txt")
        
        target_file = None
        for pat in patterns:
            full_pat = os.path.join(folder_path, pat)
            files = glob.glob(full_pat)
            if files:
                target_file = files[0]
                break
                
        if not target_file:
            return None
            
        try:
            for enc in ['utf-8', 'utf-8-sig', 'cp949', 'utf-16']:
                try:
                    with open(target_file, 'r', encoding=enc) as f:
                        return f.read().strip()
                except UnicodeDecodeError:
                    continue
            print(f"텍스트 파일 인코딩 오류: {target_file}")
            return None
        except Exception as e:
            print(f"텍스트 파일 로드 실패: {e}")
            return None