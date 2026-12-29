import sys
import os
import threading
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
    QPushButton, QLabel, QTableWidget, QTableWidgetItem, QHeaderView,
    QFileDialog, QMessageBox, QGroupBox, QComboBox, QCheckBox,
    QPlainTextEdit, QProgressBar, QSystemTrayIcon, QMenu, QDialog,
    QCalendarWidget, QSpinBox, QTimeEdit, QDateEdit, QDateTimeEdit,
    QSplitter, QFrame, QLineEdit, QScrollArea, QAbstractItemView, QTextEdit, # [추가] QTextEdit
    QSizePolicy, QGridLayout # [추가] QSizePolicy, QGridLayout
)
from PySide6.QtCore import Qt, QThread, Signal, QTimer, QTime, QDate, QDateTime, QSize, QObject, QRect # [추가] QRect
from PySide6.QtGui import QIcon, QFont, QAction, QColor, QDesktopServices, QIntValidator, QPalette, QPainter, QPen # [추가] QPen
from sheet_manager import GoogleSheetManager
from navercafe_auto import NaverCafeBot
import json
import re
import urllib.request
import urllib.error
import subprocess

# 완료(N열=0) 후 마지막 업로드로부터 이 일수가 지나면 자동 리셋 후 1차부터 재예약
AUTO_RESET_DAYS = 90
# 자동 리셋 시 1차 예약끼리 최소 간격(분)
AUTO_RESET_MIN_GAP_MIN = 10
# 자동 리셋 시 1차를 배정할 날의 최대 예약 수 (이미 잡힌 다른 예약 포함, 달력 기준)
AUTO_RESET_DAILY_MAX = 5
# 업로드 예정 시간 이 시간(시간) 전부터 사전 로그인 상태를 미리 확인/로그인
PRELOGIN_AHEAD_HOURS = 24
# 같은 아이디의 사전 로그인 재확인 간격(시간)
PRELOGIN_RECHECK_HOURS = 12
# 업로드까지 이 시간(분) 이내로 남은 아이디는 사전 로그인을 건너뜀 (업로드 때 로그인 처리)
PRELOGIN_SKIP_MIN = 30
# 어떤 아이디든 이 시간(분) 안에 업로드가 있으면 사전 로그인을 새로 시작하지 않음 (사전 로그인 한 명이 업로드 시각을 넘겨 업로드가 밀리지 않게)
PRELOGIN_UPLOAD_GUARD_MIN = 15
# 사전 로그인 중 캡챠가 뜬 아이디의 로그인 상태(쿠키) 재확인 간격(분) - 아이디/비밀번호는 입력하지 않고 수동 로그인 여부만 확인
PRELOGIN_CAPTCHA_RETRY_MIN = 30
# [보호조치 방지] 캡챠가 뜬 아이디는 이 시간(시간) 동안 자동 로그인(아이디/비밀번호 입력)을 하지 않음
# (예전엔 30초 뒤 + 30분마다 계속 다시 입력해서, 캡챠를 못 푼 로그인 실패가 쌓여 네이버 보호조치로 계정이 잠김)
CAPTCHA_COOLDOWN_HOURS = 24
# [보호조치 방지] 캡챠가 이 횟수만큼 뜨면 수동 로그인이 확인될 때까지 자동 로그인을 완전히 멈춤 (1 = 캡챠 뒤 재시도 없음)
CAPTCHA_MAX_AUTO_HITS = 1
# 캡챠 판단 방식 번호. 판단 방식을 고치면 올림 -> 예전 방식으로 남은 캡챠 기록(오탐 가능)은 무시
CAPTCHA_RULE = 2
# [보호조치 방지] 같은 아이디에 아이디/비밀번호를 넣는 자동 로그인은 이 시간(시간)에 한 번까지만
AUTO_LOGIN_MIN_INTERVAL_HOURS = 6
# 여러 아이디를 연달아 자동 로그인하면 캡챠가 잘 뜨므로 자동 로그인 사이 최소 간격(초) - 매번 이 범위에서 랜덤
AUTO_LOGIN_GAP_SEC = (300, 600)
# [이상 감지 방지] 사전 로그인/세션 유지에서 다른 아이디의 크롬을 열기 전 최소 간격(초) - 매번 이 범위에서 랜덤
# (한 PC(IP)에서 여러 아이디를 몇 분 사이에 연달아 바꿔 들어가면 네이버가 이상 접속으로 보고 캡챠/보호조치를 검)
# 대기는 스케줄러를 막지 않음 - 기다리는 동안에도 업로드 예약은 바로 실행
PRELOGIN_ID_GAP_SEC = (300, 600)
# [이상 감지 방지] 업로드하면서 다른 아이디로 바꿀 때 직전 아이디의 크롬을 닫은 뒤 기다리는 최소 간격(초)
UPLOAD_ID_GAP_SEC = (60, 150)
# [이상 감지 방지] 사전 로그인에서 로그인이 확인되면 바로 닫지 않고 네이버/카페를 둘러보는 시간(초)
PRELOGIN_DWELL_SEC = (60, 120)
# [이상 감지 방지] 새벽 세션 유지에서 둘러보는 시간(초)
KEEPALIVE_DWELL_SEC = (30, 60)
# [세션 유지] 매일 새벽 이 시간대(시)에 시트의 모든 아이디 브라우저를 한 번씩 열어 네이버/카페에 접속해 로그인 세션을 갱신
# (업로드가 몇 주씩 없는 아이디는 접속이 없어 로그인이 풀리기 쉬움).
# 보호조치 방지를 위해 새벽에는 아이디/비밀번호를 입력하지 않음 - 살아 있는 세션만 갱신하고, 풀린 아이디는 업로드 24시간 전 사전 로그인에서 처리
SESSION_KEEPALIVE_HOURS = (3, 6)
# 세션 유지 확인 사이 랜덤 간격(초) - 여러 아이디가 한꺼번에 접속하는 패턴을 피함
SESSION_KEEPALIVE_GAP_SEC = (180, 360)
# 세션 유지는 이 일수 동안 로그인이 확인된 적 없는 아이디만 (오래된 순서로) 처리 - 매일 모든 아이디를 열지 않음
KEEPALIVE_IDLE_DAYS = 3
# 업로드 실패 시 재시도 간격(분): 1번째 실패 후 10분, 2번째 실패 후 30분 뒤 재시도, 3번째 실패하면 일정 칸에 에러 기록
# (예전엔 1분마다 바로 재시도해서 네이버 쪽 일시적 문제(서버 지연·연속 작업 제한 등)가 풀리기 전에 3번 다 실패하던 문제)
UPLOAD_RETRY_DELAY_MIN = [10, 30]
# 업로드 중 캡챠로 로그인하지 못했을 때 일정 칸에 기록하는 문구 ('캡챠'가 들어가면 대시보드에서 따로 표시)
CAPTCHA_ERROR_MSG = "[캡챠] 자동입력 방지 때문에 로그인 불가 - 브라우저에서 수동로그인 필요"

def count_reservations_by_day(tasks):
    """날짜(YYYY-MM-DD)별 예약 건수 (달력과 같은 기준: 미완료 작업의 next_run)"""
    counts = {}
    for t in tasks:
        if t.get('is_completed'): continue
        nr = str(t.get('next_run', '')).strip()
        if nr:
            counts[nr[:10]] = counts.get(nr[:10], 0) + 1
    return counts

def reset_countdown(last_upload, remain_count):
    """자동 리셋까지 남은 일수 표시 문자열과 정렬 키 반환 (정렬 키 None = 리셋 대상 아님)"""
    from datetime import datetime, timedelta
    if str(remain_count).strip() != '0' or not last_upload:
        return "-", None
    try:
        last_dt = datetime.strptime(last_upload, "%Y-%m-%d %H:%M") if len(last_upload) > 10 else datetime.strptime(last_upload, "%Y-%m-%d")
    except ValueError:
        return "-", None
    reset_dt = last_dt + timedelta(days=AUTO_RESET_DAYS)
    days_left = (reset_dt.date() - datetime.now().date()).days
    if datetime.now() >= reset_dt:
        return "리셋 대기", 0
    return f"D-{days_left} ({reset_dt:%m-%d})", days_left

class SortableItem(QTableWidgetItem):
    """표시 문자열과 별도의 정렬 키로 정렬되는 셀 (키 없는 셀은 맨 뒤)"""
    def __init__(self, text, sort_key):
        super().__init__(text)
        self.sort_key = sort_key

    def __lt__(self, other):
        a = self.sort_key if self.sort_key is not None else float('inf')
        b = getattr(other, 'sort_key', None)
        b = b if b is not None else float('inf')
        return a < b

def get_data_dir():
    import os
    user_profile = os.environ.get('USERPROFILE', os.path.expanduser('~'))
    data_dir = os.path.join(user_profile, 'navercafe_auto_data')
    if not os.path.exists(data_dir):
        try:
            os.makedirs(data_dir)
        except:
            pass
    return data_dir

def get_profile_dir(uid):
    """아이디 전용 크롬 프로필 폴더 (로그인 쿠키가 여기에 저장됨).
    시트 아이디 앞뒤 공백 때문에 다른 폴더가 생겨 로그인이 풀린 것처럼 보이지 않게 공백을 떼어 씀
    (예전에 공백 포함 이름으로 만들어진 폴더만 있으면 그 폴더를 그대로 사용)"""
    raw = str(uid or "")
    base = os.path.join(get_data_dir(), "chrome_profiles")
    clean = os.path.abspath(os.path.join(base, raw.strip()))
    legacy = os.path.abspath(os.path.join(base, raw))
    if raw != raw.strip() and os.path.isdir(legacy) and not os.path.isdir(clean):
        return legacy
    return clean

def get_port_for_id(uid):
    if not uid: return 9222
    uid = str(uid).strip()
    port_file = os.path.join(get_data_dir(), 'port_mapping.json')
    mapping = {}
    if os.path.exists(port_file):
        try:
            with open(port_file, 'r', encoding='utf-8') as f:
                mapping = json.load(f)
        except:
            pass
            
    if uid in mapping:
        return mapping[uid]
        
    used_ports = set(mapping.values())
    new_port = 9222
    while new_port in used_ports:
        new_port += 1
        
    mapping[uid] = new_port
    try:
        with open(port_file, 'w', encoding='utf-8') as f:
            json.dump(mapping, f, ensure_ascii=False, indent=4)
    except:
        pass
        
    return new_port

def set_port_for_id(uid, port):
    """사전 로그인 화면에서 바꾼 포트 저장. 다른 아이디가 쓰는 포트면 저장하지 않고 False
    (두 아이디가 같은 포트를 쓰면 다른 아이디의 크롬(프로필)에 붙어 세션이 꼬임)"""
    if not uid: return False
    uid = str(uid).strip()
    port_file = os.path.join(get_data_dir(), 'port_mapping.json')
    mapping = {}
    if os.path.exists(port_file):
        try:
            with open(port_file, 'r', encoding='utf-8') as f:
                mapping = json.load(f)
        except:
            pass
            
    if any(int(p) == int(port) and u != uid for u, p in mapping.items()):
        return False
    mapping[uid] = int(port)
    try:
        with open(port_file, 'w', encoding='utf-8') as f:
            json.dump(mapping, f, ensure_ascii=False, indent=4)
    except:
        pass
    return True

class TaskCountCalendar(QCalendarWidget):
    """날짜별 예약 건수를 표시하는 커스텀 달력 위젯"""
    def __init__(self, tasks, parent=None):
        super().__init__(parent)
        self.tasks = tasks
        self.task_counts = self._calculate_counts()

    def _calculate_counts(self):
        counts = {}
        for t in self.tasks:
            nr = t.get('next_run', '')
            if nr:
                date_str = nr.split()[0] if " " in nr else nr
                counts[date_str] = counts.get(date_str, 0) + 1
        return counts

    def paintCell(self, painter, rect, date):
        is_selected = (date == self.selectedDate())
        
        if is_selected:
            painter.save()
            # 1. 배경 채우기 (선명한 옅은 파란색)
            painter.setBrush(QColor("#a0c8f0")) # 더 선명한 파란색
            # [추가] 테두리도 그려서 더 명확하게 표시
            painter.setPen(QPen(QColor("#3a86ff"), 2)) # 진한 파란색 테두리
            painter.drawRect(rect.adjusted(1, 1, -1, -1))
            
            # 2. 날짜 텍스트 (검은색으로 명확하게)
            painter.setPen(Qt.black)
            font = painter.font()
            font.setBold(True)
            painter.setFont(font)
            painter.drawText(rect, Qt.AlignCenter, str(date.day()))
            painter.restore()
        else:
            super().paintCell(painter, rect, date)
            
        # 3. 태스크 건수 표시
        date_str = date.toString("yyyy-MM-dd")
        count = self.task_counts.get(date_str, 0)
        
        if count > 0:
            painter.save()
            painter.setPen(QColor("#ffffff"))
            font = painter.font()
            font.setPointSize(8)
            font.setBold(True)
            painter.setFont(font)
            
            count_text = f"{count}건"
            bg_rect = QRect(rect.right() - 25, rect.top() + 2, 22, 14)
            painter.setBrush(QColor("#67c23a"))
            painter.setPen(Qt.NoPen)
            painter.drawRoundedRect(bg_rect, 4, 4)
            
            painter.setPen(QColor("#ffffff"))
            painter.drawText(bg_rect, Qt.AlignCenter, count_text)
            painter.restore()

class DatePickerDialog(QDialog):
    def __init__(self, current_text="", tasks=None, parent=None):
        super().__init__(parent)
        self.tasks = tasks if tasks else []
        self.setWindowTitle("첫 실행 일시 설정")
        self.resize(600, 400)
        self.setStyleSheet("background-color: white;")
        
        main_layout = QVBoxLayout(self)
        main_layout.setSpacing(20)
        main_layout.setContentsMargins(30, 30, 30, 30)
        
        lbl_info = QLabel("게시글을 처음으로 실행할 날짜와 시간을 선택하세요.")
        lbl_info.setStyleSheet("font-size: 14pt; font-weight: bold; color: #333; margin-bottom: 20px;")
        lbl_info.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(lbl_info)
        
        # 컨텐츠 영역 (달력 + 시간)
        content_layout = QHBoxLayout()
        content_layout.setSpacing(30)
        
        # 1. 왼쪽: 달력 (커스텀 스타일링 강화)
        self.calendar = TaskCountCalendar(self.tasks)
        self.calendar.setGridVisible(True)
        self.calendar.setVerticalHeaderFormat(QCalendarWidget.NoVerticalHeader)
        
        # [수정] Palette 강제 적용 (시스템 테마 오버라이드)
        p = self.calendar.palette()
        p.setColor(QPalette.Highlight, QColor("#add8e6")) # 옅은 파란색 (선택 시)
        p.setColor(QPalette.HighlightedText, Qt.black)
        p.setColor(QPalette.Inactive, QPalette.Highlight, QColor("#add8e6")) # 비활성 상태에서도 색상 유지
        p.setColor(QPalette.Inactive, QPalette.HighlightedText, Qt.black)
        self.calendar.setPalette(p)
        
        self.calendar.setStyleSheet("""
            QCalendarWidget QAbstractItemView {
                selection-background-color: #a0c8f0;
                selection-color: black;
                background-color: white;
                outline: none;
            }
            QCalendarWidget QAbstractItemView:disabled {
                selection-background-color: #a0c8f0;
                selection-color: black;
            }
            QCalendarWidget QWidget#qt_calendar_navigationbar { 
                background-color: #409eff; 
                min-height: 40px; 
            }
            QCalendarWidget QToolButton {
                color: white;
                background-color: transparent;
                border: none;
                font-weight: bold;
                font-size: 14px;
                margin: 5px;
                padding: 5px;
            }
            QCalendarWidget QToolButton:hover {
                background-color: rgba(255, 255, 255, 0.2);
                border-radius: 4px;
            }
            QCalendarWidget QToolButton#qt_calendar_monthbutton {
                padding-right: 20px;
                width: 100px;
            }
            QCalendarWidget QToolButton#qt_calendar_monthbutton::menu-indicator {
                subcontrol-position: center right;
                image: none; 
                width: 10px;
            }
            QCalendarWidget QSpinBox {
                width: 50px;
                font-size: 14px;
                background-color: white;
                selection-background-color: #409eff;
            }
        """)
        # [추가] 선택 변경 시 달력 강제 업데이트 (그리기 갱신)
        self.calendar.selectionChanged.connect(self.calendar.update)
        content_layout.addWidget(self.calendar)

        # 2. 시간 설정 (우측 패널)
        grp_time = QFrame() # Changed to QFrame
        grp_time.setStyleSheet("""
            QFrame {
                background-color: #f8f9fa;
                border: 1px solid #ebeef5;
                border-radius: 8px;
            }
        """)
        vbox_time = QVBoxLayout(grp_time)
        vbox_time.setContentsMargins(15, 15, 15, 15) # Adjusted margins
        vbox_time.setSpacing(15) # Adjusted spacing

        lbl_title = QLabel("시간 설정")
        lbl_title.setStyleSheet("font-size: 11pt; color: #606266; border: none;") # Adjusted style
        lbl_title.setAlignment(Qt.AlignCenter)
        vbox_time.addWidget(lbl_title)

        vbox_time.addStretch()

        # 시간 (Hour)
        hbox_h = QHBoxLayout()
        self.btn_h_minus = QPushButton("－")
        self.hour_edit = QLineEdit("12") # Replaced QLabel with QLineEdit
        self.hour_edit.setValidator(QIntValidator(0, 23)) # Added validator
        self.hour_edit.setAlignment(Qt.AlignCenter)
        self.hour_edit.setStyleSheet("font-size: 18pt; font-weight: bold; color: #303133; min-width: 60px; background: white; border: 1px solid #dcdfe6; border-radius: 4px;")
        self.btn_h_plus = QPushButton("＋")

        self.setup_time_widgets(self.btn_h_minus, self.hour_edit, self.btn_h_plus)
        hbox_h.addWidget(self.btn_h_minus)
        hbox_h.addWidget(self.hour_edit)
        hbox_h.addWidget(self.btn_h_plus)

        # 분 (Minute)
        hbox_m = QHBoxLayout()
        self.btn_m_minus = QPushButton("－")
        self.min_edit = QLineEdit("00") # Replaced QLabel with QLineEdit
        self.min_edit.setValidator(QIntValidator(0, 59)) # Added validator
        self.min_edit.setAlignment(Qt.AlignCenter)
        self.min_edit.setStyleSheet("font-size: 18pt; font-weight: bold; color: #303133; min-width: 60px; background: white; border: 1px solid #dcdfe6; border-radius: 4px;")
        self.btn_m_plus = QPushButton("＋")

        self.setup_time_widgets(self.btn_m_minus, self.min_edit, self.btn_m_plus)
        hbox_m.addWidget(self.btn_m_minus)
        hbox_m.addWidget(self.min_edit)
        hbox_m.addWidget(self.btn_m_plus)

        vbox_time.addLayout(self.create_labeled_layout("시 (Hour)", hbox_h))
        vbox_time.addSpacing(10) # Added spacing
        vbox_time.addLayout(self.create_labeled_layout("분 (Min)", hbox_m))
        vbox_time.addStretch()

        content_layout.addWidget(grp_time)
        content_layout.setStretch(0, 3) # 달력 넓게
        content_layout.setStretch(1, 2) # 시간 좁게

        main_layout.addLayout(content_layout)

        # 하단: 선택 정보 및 버튼
        bottom_layout = QVBoxLayout()

        self.lbl_selected_display = QLabel("")
        self.lbl_selected_display.setStyleSheet("""
            background-color: #ecf5ff; border: 1px solid #d9ecff; border-radius: 4px;
            color: #409eff; font-size: 11pt; font-weight: bold; padding: 10px;
        """)
        self.lbl_selected_display.setAlignment(Qt.AlignCenter)
        bottom_layout.addWidget(self.lbl_selected_display)
        bottom_layout.addSpacing(10)

        btn_box = QHBoxLayout()
        btn_box.addStretch()

        self.btn_ok = QPushButton("설정 완료 (OK)")
        self.btn_ok.setCursor(Qt.PointingHandCursor)
        self.btn_ok.setStyleSheet("""
            padding: 12px 30px; font-size: 10pt; font-weight: bold; color: white;
            background-color: #409eff; border-radius: 4px; border: none;
        """)
        self.btn_ok.clicked.connect(self.accept)

        self.btn_cancel = QPushButton("취소")
        self.btn_cancel.setCursor(Qt.PointingHandCursor)
        self.btn_cancel.setStyleSheet("""
            padding: 12px 20px; font-size: 10pt; color: #606266;
            background-color: white; border: 1px solid #dcdfe6; border-radius: 4px;
        """)
        self.btn_cancel.clicked.connect(self.reject)

        btn_box.addWidget(self.btn_cancel)
        btn_box.addWidget(self.btn_ok)
        bottom_layout.addLayout(btn_box)

        main_layout.addLayout(bottom_layout)

        # 로직 연결
        self.cur_hour = 12
        self.cur_min = 0

        self.btn_h_minus.clicked.connect(lambda: self.adjust_time('h', -1))
        self.btn_h_plus.clicked.connect(lambda: self.adjust_time('h', 1))
        self.btn_m_minus.clicked.connect(lambda: self.adjust_time('m', -1)) # 1분 단위
        self.btn_m_plus.clicked.connect(lambda: self.adjust_time('m', 1))

        # [추가] 텍스트 입력 시 업데이트 연결
        self.hour_edit.editingFinished.connect(lambda: self.update_from_input('h'))
        self.min_edit.editingFinished.connect(lambda: self.update_from_input('m'))

        self.calendar.selectionChanged.connect(self.update_display)

        # 초기값 로드
        self.load_initial_datetime(current_text)
        self.update_display()

    def setup_time_widgets(self, btn_minus, widget, btn_plus): # Changed lbl to widget
        btn_style = """
            QPushButton {
                background-color: #f0f2f5; border: 1px solid #dcdfe6; border-radius: 4px;
                font-size: 16px; font-weight: bold; min-width: 40px; min-height: 40px;
            }
            QPushButton:hover { background-color: #e6e8eb; color: #409eff; }
            QPushButton:pressed { background-color: #dcdfe6; }
        """
        btn_minus.setStyleSheet(btn_style)
        btn_plus.setStyleSheet(btn_style)

        # widget style already set in init

    def create_labeled_layout(self, title, control_layout):
        v = QVBoxLayout()
        l = QLabel(title)
        l.setStyleSheet("color: #909399; font-size: 10pt; font-weight: bold;")
        l.setAlignment(Qt.AlignCenter)
        v.addWidget(l)
        v.addLayout(control_layout)
        return v

    def adjust_time(self, type_, delta):
        if type_ == 'h':
            self.cur_hour = (self.cur_hour + delta) % 24
            self.hour_edit.setText(f"{self.cur_hour:02d}") # Updated to hour_edit
        else:
            self.cur_min = (self.cur_min + delta) % 60
            self.min_edit.setText(f"{self.cur_min:02d}") # Updated to min_edit
        self.update_display()

    def update_from_input(self, type_):
        if type_ == 'h':
            try:
                val = int(self.hour_edit.text())
                if 0 <= val <= 23:
                    self.cur_hour = val
                else:
                    self.hour_edit.setText(f"{self.cur_hour:02d}") # Revert if invalid
            except ValueError:
                self.hour_edit.setText(f"{self.cur_hour:02d}") # Revert if not a number
        else:
            try:
                val = int(self.min_edit.text())
                if 0 <= val <= 59:
                    self.cur_min = val
                else:
                    self.min_edit.setText(f"{self.cur_min:02d}") # Revert if invalid
            except ValueError:
                self.min_edit.setText(f"{self.cur_min:02d}") # Revert if not a number
        self.update_display()

    def load_initial_datetime(self, text):
        dt = QDateTime.currentDateTime()
        if text:
            try:
                if len(text) > 10:
                    dt = QDateTime.fromString(text, "yyyy-MM-dd HH:mm")
                else:
                    dt = QDateTime.fromString(text, "yyyy-MM-dd")
            except:
                pass

        self.calendar.setSelectedDate(dt.date())
        self.cur_hour = dt.time().hour()
        self.cur_min = dt.time().minute()

        self.hour_edit.setText(f"{self.cur_hour:02d}") # Updated to hour_edit
        self.min_edit.setText(f"{self.cur_min:02d}") # Updated to min_edit

    def update_display(self):
        d_str = self.calendar.selectedDate().toString("yyyy-MM-dd")
        t_str = f"{self.cur_hour:02d}:{self.cur_min:02d}"
        self.lbl_selected_display.setText(f"선택된 일시: {d_str} {t_str}")

    def get_datetime_str(self):
        d_str = self.calendar.selectedDate().toString("yyyy-MM-dd")
        t_str = f"{self.cur_hour:02d}:{self.cur_min:02d}"
        return f"{d_str} {t_str}"

class CalendarDialog(QDialog):
    def __init__(self, tasks, parent=None):
        super().__init__(parent)
        self.tasks = tasks
        self.setWindowTitle("일정 달력 (Calendar)")
        self.setFixedSize(700, 650)
        self.setStyleSheet("background-color: white;")
        
        self.current_date = QDate.currentDate()
        self.init_ui()
        
    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        # Header (Month/Year with Prev/Next buttons)
        header_layout = QHBoxLayout()
        btn_prev = QPushButton("◀ 이전달")
        btn_prev.setCursor(Qt.PointingHandCursor)
        btn_prev.setFixedSize(100, 40)
        btn_prev.setStyleSheet("background-color: #f0f2f5; border: 1px solid #dcdfe6; border-radius: 4px; font-weight: bold;")
        btn_prev.clicked.connect(self.prev_month)
        
        self.lbl_month = QLabel()
        self.lbl_month.setAlignment(Qt.AlignCenter)
        self.lbl_month.setStyleSheet("font-size: 20pt; font-weight: bold; color: #303133;")
        
        btn_next = QPushButton("다음달 ▶")
        btn_next.setCursor(Qt.PointingHandCursor)
        btn_next.setFixedSize(100, 40)
        btn_next.setStyleSheet("background-color: #f0f2f5; border: 1px solid #dcdfe6; border-radius: 4px; font-weight: bold;")
        btn_next.clicked.connect(self.next_month)
        
        today_btn = QPushButton("오늘")
        today_btn.setCursor(Qt.PointingHandCursor)
        today_btn.setFixedSize(60, 40)
        today_btn.setStyleSheet("background-color: #e6f7ff; color: #1890ff; border: 1px solid #91d5ff; border-radius: 4px; font-weight: bold;")
        today_btn.clicked.connect(self.go_today)
        
        header_layout.addWidget(btn_prev)
        header_layout.addStretch()
        header_layout.addWidget(self.lbl_month)
        header_layout.addStretch()
        header_layout.addWidget(today_btn)
        header_layout.addWidget(btn_next)
        
        layout.addLayout(header_layout)
        
        # Calendar Grid
        self.grid_layout = QGridLayout()
        self.grid_layout.setSpacing(5)
        layout.addLayout(self.grid_layout, 1)
        
        self.update_calendar()
        
    def prev_month(self):
        self.current_date = self.current_date.addMonths(-1)
        self.update_calendar()
        
    def next_month(self):
        self.current_date = self.current_date.addMonths(1)
        self.update_calendar()
        
    def go_today(self):
        self.current_date = QDate.currentDate()
        self.update_calendar()
        
    def update_calendar(self):
        # Clear old grid
        for i in reversed(range(self.grid_layout.count())): 
            widget = self.grid_layout.itemAt(i).widget()
            if widget:
                widget.setParent(None)
                
        self.lbl_month.setText(self.current_date.toString("yyyy년 M월"))
        
        days_of_week = ["일", "월", "화", "수", "목", "금", "토"]
        for i, day in enumerate(days_of_week):
            lbl = QLabel(day)
            lbl.setAlignment(Qt.AlignCenter)
            style = "font-weight: bold; font-size: 13pt; padding: 5px; background-color: #f8f9fa; border-top: 2px solid #e4e7ed; border-bottom: 2px solid #e4e7ed;"
            if i == 0: style += " color: #f56c6c;"
            elif i == 6: style += " color: #409eff;"
            else: style += " color: #606266;"
            lbl.setStyleSheet(style)
            self.grid_layout.addWidget(lbl, 0, i)
            
        # Group tasks by date
        task_dict = {}
        for t in self.tasks:
            nr = t.get('next_run', '')
            if not nr: continue
            
            # extract "YYYY-MM-DD"
            date_str = nr.split()[0] if " " in nr else nr
            if date_str not in task_dict:
                task_dict[date_str] = []
            task_dict[date_str].append(t)
            
        first_day = QDate(self.current_date.year(), self.current_date.month(), 1)
        first_day_of_week = int(first_day.dayOfWeek()) % 7 # 0 is Sunday
        
        row: int = 1
        col: int = first_day_of_week
        days_in_month = int(self.current_date.daysInMonth())
        
        # Draw blanks before first day
        for c in range(col):
            b_frame = QFrame()
            b_frame.setStyleSheet("background-color: #fafbfc; border: 1px solid #ebeef5; border-radius: 4px;")
            self.grid_layout.addWidget(b_frame, row, c)
            
        # Draw days
        for day in range(1, days_in_month + 1):
            cell_frame = QFrame()
            cell_frame.setFrameShape(QFrame.StyledPanel)
            cell_frame.setStyleSheet("""
                QFrame { background-color: white; border: 1px solid #ebeef5; border-radius: 4px; }
                QFrame:hover { background-color: #f0f9eb; border: 1px solid #c2e7b0; }
            """)
            
            cell_layout = QVBoxLayout(cell_frame)
            cell_layout.setContentsMargins(5, 5, 5, 5)
            cell_layout.setSpacing(2)
            
            # 날짜 라벨
            lbl_day = QLabel(str(day))
            lbl_day.setAlignment(Qt.AlignLeft | Qt.AlignTop)
            day_style = "font-size: 13pt; font-weight: bold; border: none; background: transparent;"
            
            if self.current_date.year() == QDate.currentDate().year() and self.current_date.month() == QDate.currentDate().month() and day == QDate.currentDate().day():
                # Today highlight
                day_style += " color: white; background-color: #409eff; border-radius: 12px; min-width: 24px; max-width: 24px; min-height: 24px; max-height: 24px;"
                lbl_day.setAlignment(Qt.AlignCenter)
            elif col == 0: day_style += " color: #f56c6c;"
            elif col == 6: day_style += " color: #409eff;"
            else: day_style += " color: #606266;"
            
            lbl_day.setStyleSheet(day_style)
            cell_layout.addWidget(lbl_day, 0, Qt.AlignLeft | Qt.AlignTop)
            
            date_str = f"{self.current_date.year()}-{self.current_date.month():02d}-{day:02d}"
            day_tasks = task_dict.get(date_str, [])
            
            # 태스크 건수 마커
            if day_tasks:
                cnt_lbl = QLabel(f"{len(day_tasks)} 건")
                cnt_lbl.setAlignment(Qt.AlignCenter)
                cnt_lbl.setStyleSheet("color: white; background-color: #67c23a; font-weight: bold; font-size: 11pt; border-radius: 4px; padding: 3px;")
                cell_layout.addWidget(cnt_lbl, 0, Qt.AlignCenter)
                
                # 툴팁 구성 (이름 / 카페명 / 주차)
                tooltip_lines = [f"【 {date_str} 예약 현황 】"]
                for t in day_tasks:
                    stage = t.get('stage_name', "")
                    remain = t.get('remain_count', t.get('upload_count', ''))
                    disp = stage if stage else f"{remain} 남음"
                    tooltip_lines.append(f"• {t['name']} / {t['cafe_name']} / {disp}")
                cell_frame.setToolTip("\n".join(tooltip_lines))
                # Add hover hand
                cell_frame.setCursor(Qt.PointingHandCursor)
            else:
                cell_layout.addStretch()
                
            self.grid_layout.addWidget(cell_frame, row, col)
            
            col += 1
            if col > 6:
                col = 0
                row += 1
                
        # Fill remaining with blanks
        while row < 7:
            if col > 6:
                col = 0
                row += 1
                if row > 6: break
            
            dummy_frame = QFrame()
            dummy_frame.setStyleSheet("background-color: #fafbfc; border: 1px solid #ebeef5; border-radius: 4px;")
            self.grid_layout.addWidget(dummy_frame, row, col)
            col += 1
            
        for r in range(1, 7):
            self.grid_layout.setRowStretch(r, 1)
        for c in range(7):
            self.grid_layout.setColumnStretch(c, 1)

class WorkerSignals(QObject):
    log = Signal(str)
    alert = Signal(str, str, str) # key(같은 key의 팝업은 하나만 유지), title, message
    prelogin = Signal(object) # 사전 로그인 진행 상태 (대시보드 안내 줄 갱신용)
    finished = Signal()

class TaskLoaderThread(QThread):
    tasksLoaded = Signal(object) # list or None
    errorOccurred = Signal(str)

    def __init__(self, sheet_mgr):
        super().__init__()
        self.sheet_mgr = sheet_mgr

    def run(self):
        try:
            tasks = self.sheet_mgr.get_tasks()
            self.tasksLoaded.emit(tasks)
        except Exception as e:
            self.errorOccurred.emit(str(e))

class UpdateCheckThread(QThread):
    update_available = Signal(str, str) # version, download_url
    error_occurred = Signal(str)

    def run(self):
        try:
            url = "https://api.github.com/repos/pengyu21/cafe_auto_1year/releases/latest"
            req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'})
            with urllib.request.urlopen(req, timeout=10) as response:
                data = json.loads(response.read().decode('utf-8'))
                
                latest_version = data.get('tag_name', '')
                if latest_version.startswith('v'):
                    latest_version = latest_version[1:]
                
                assets = data.get('assets', [])
                download_url = ""
                for asset in assets:
                    if asset['name'].lower().endswith('.exe'):
                        download_url = asset['browser_download_url']
                        break
                        
                if latest_version and download_url:
                    self.update_available.emit(latest_version, download_url)
        except urllib.error.HTTPError as e:
            if e.code != 404: # 404 means no release found, ignore.
                self.error_occurred.emit(f"HTTP Error: {e.code}")
        except Exception as e:
            self.error_occurred.emit(str(e))

class UpdateDownloadThread(QThread):
    progress = Signal(int)
    finished = Signal(str) # temporary file path
    error_occurred = Signal(str)

    def __init__(self, download_url):
        super().__init__()
        self.download_url = download_url

    def run(self):
        try:
            # exe와 같은 폴더에 받기 (바로가기 등으로 작업 폴더가 달라도 안전)
            temp_file = os.path.join(os.path.dirname(sys.executable), "NaverCafeAuto_update.exe")

            req = urllib.request.Request(self.download_url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(req, timeout=15) as response:
                total_size = int(response.headers.get('content-length', 0))
                downloaded = 0
                block_size = 8192
                with open(temp_file, 'wb') as f:
                    while True:
                        buffer = response.read(block_size)
                        if not buffer:
                            break
                        f.write(buffer)
                        downloaded += len(buffer)
                        if total_size > 0:
                            percent = int((downloaded / total_size) * 100)
                            self.progress.emit(percent)

            # 받다가 끊긴 파일로 교체되지 않도록 크기 확인
            if total_size > 0 and downloaded != total_size:
                os.remove(temp_file)
                raise IOError(f"다운로드가 완료되지 않았습니다. ({downloaded}/{total_size} bytes)")

            self.finished.emit(temp_file)
        except Exception as e:
            self.error_occurred.emit(str(e))


__version__ = "1.64"

# ── 살아 있음 신호 (v1.60) ─────────────────────────────────────────
# 웹 '카페 자동 업로드 현황'·통합 대시보드가 프로그램이 켜져 있는지, 어느 PC 에서 도는지 알 수 있게
# '카페작업리스트' 1행 Q1 칸에 'PC이름|시각|예약모드 ON/OFF|v버전' 을 2분마다 적는다. 프로그램을 닫으면 '종료'.
# (Q1 은 1행에만 쓰는 빈 칸 — 작업 행·머리글(2행)과 겹치지 않음)
HEARTBEAT_CELL = "Q1"
HEARTBEAT_SEC = 120
PC_NAME = os.environ.get("COMPUTERNAME", "") or "PC 미상"

class MainApp(QMainWindow):
    def __init__(self):
        super().__init__()
        # App Info
        self.setWindowTitle(f'네이버 카페 자동 포스팅 (Naver Cafe Auto) v{__version__}')
        self.resize(1500, 850) # 넓이 조정 (1300 -> 1500)
        
        self.sheet_mgr = GoogleSheetManager()
        self.tasks = []
        self.task_layouts = {} # 작업별 컨텐츠 순서 저장
        self.default_order = ["before_img", "after_img", "body"]
        
        self.init_ui()
        self.apply_stylesheet()
        
        # 상태바에 버전 및 상태 표시
        self.statusBar().showMessage(f"버전: {__version__} - 대기 중")
        self.statusBar().setStyleSheet("color: #606266; font-weight: bold;")
        
        self.first_load_completed = False
        self.is_updating = False

        # 프로그램 시작 시 업데이트 먼저 확인 → 최신이면 시트 불러오기 (예약 모드가 구버전으로 돌지 않도록)
        QTimer.singleShot(100, self.check_for_updates)

        # 살아 있음 신호: 켜자마자 한 번, 이후 2분마다 (시트 쓰기는 별도 스레드 — 화면이 멈추지 않게)
        self._hb_lock = threading.Lock()
        self._hb_timer = QTimer(self)
        self._hb_timer.timeout.connect(self._send_heartbeat)
        self._hb_timer.start(HEARTBEAT_SEC * 1000)
        QTimer.singleShot(5000, self._send_heartbeat)

    def _heartbeat_text(self, state=None):
        from datetime import datetime
        if state is None:
            state = "예약모드 ON" if getattr(self, 'scheduler_running', False) else "예약모드 OFF"
        return f"{PC_NAME}|{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}|{state}|v{__version__}"

    def _send_heartbeat(self):
        text = self._heartbeat_text()
        def work():
            if not self._hb_lock.acquire(blocking=False):
                return   # 앞의 기록이 아직 안 끝났으면 이번은 건너뜀
            try:
                self.sheet_mgr.task_sheet.update_acell(HEARTBEAT_CELL, text)
            except Exception as e:
                print(f"살아 있음 신호 기록 실패: {e}")
            finally:
                self._hb_lock.release()
        threading.Thread(target=work, daemon=True).start()

    def closeEvent(self, event):
        # 닫을 때 '종료' 를 남겨 웹 대시보드가 바로 '프로그램 꺼짐' 으로 알 수 있게 (실패해도 닫기는 그대로)
        try:
            self._hb_timer.stop()
            self.sheet_mgr.task_sheet.update_acell(HEARTBEAT_CELL, self._heartbeat_text("종료"))
        except Exception as e:
            print(f"종료 신호 기록 실패: {e}")
        super().closeEvent(event)

    def check_for_updates(self):
        # 스크립트(.py) 실행 시에는 exe 교체가 불가하므로 업데이트 생략
        if not getattr(sys, 'frozen', False):
            self.load_tasks()
            return
        self.log(f"업데이트 확인 중... (현재 버전: v{__version__})")
        self.update_checker = UpdateCheckThread()
        self.update_checker.update_available.connect(self.on_update_available)
        self.update_checker.error_occurred.connect(lambda msg: self.log(f"업데이트 확인 실패: {msg} (현재 버전으로 실행)"))
        self.update_checker.finished.connect(self.on_update_check_finished)
        self.update_checker.start()

    def on_update_check_finished(self):
        # 업데이트를 받는 중이 아니면 평소처럼 시작
        if not self.is_updating:
            self.load_tasks()

    def on_update_available(self, latest_version, download_url):
        current_version = __version__
        def parse_version(v):
            try:
                return tuple(map(int, (v.split("."))))
            except:
                return (0,0,0)
                
        if parse_version(latest_version) > parse_version(current_version):
            # 묻지 않고 자동 업데이트
            self.is_updating = True
            self.log(f"새 버전 v{latest_version} 발견 → 자동 업데이트를 시작합니다.")
            self.start_download(download_url, latest_version)
        else:
            self.log(f"최신 버전입니다. (v{current_version})")

    def start_download(self, download_url, latest_version=""):
        self.progress_dialog = QDialog(self)
        self.progress_dialog.setWindowTitle("업데이트 다운로드 중")
        self.progress_dialog.setFixedSize(400, 100)
        self.progress_dialog.setWindowFlag(Qt.WindowContextHelpButtonHint, False)

        layout = QVBoxLayout(self.progress_dialog)
        layout.addWidget(QLabel(f"최신 버전(v{latest_version})을 다운로드하고 있습니다.\n완료되면 자동으로 다시 실행됩니다..."))
        
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        layout.addWidget(self.progress_bar)
        
        self.progress_dialog.setModal(True)
        self.progress_dialog.show()
        
        self.downloader = UpdateDownloadThread(download_url)
        self.downloader.progress.connect(self.progress_bar.setValue)
        self.downloader.finished.connect(self.on_download_finished)
        self.downloader.error_occurred.connect(self.on_download_error)
        self.downloader.start()

    def on_download_error(self, err_msg):
        if hasattr(self, 'progress_dialog'):
            self.progress_dialog.accept()
        # 업데이트 실패 시 현재 버전으로 계속 진행
        self.log(f"업데이트 다운로드 실패: {err_msg} (현재 버전으로 실행)")
        self.is_updating = False
        self.load_tasks()

    def on_download_finished(self, temp_file_path):
        if hasattr(self, 'progress_dialog'):
            self.progress_dialog.accept()

        exe_name = sys.executable
        bat_path = os.path.join(os.path.dirname(exe_name), "update_script.bat")

        # 기존 exe가 완전히 종료될 때까지 교체 재시도 (최대 약 30초) 후 새 버전 실행
        # (콘솔 없는 실행에서는 timeout 명령이 즉시 실패하므로 ping으로 대기)
        bat_content = f"""@echo off
set /a n=0
:retry
ping -n 3 127.0.0.1 >nul
copy /y "{temp_file_path}" "{exe_name}" >nul
if not errorlevel 1 goto ok
set /a n+=1
if %n% lss 15 goto retry
goto launch
:ok
del "{temp_file_path}"
:launch
start "" "{exe_name}"
del "%~f0"
"""
        with open(bat_path, "w", encoding="euc-kr") as f:
            f.write(bat_content)

        # PyInstaller onefile 환경변수를 넘기면 새 exe가 종료된 현재 프로세스의 임시폴더(_MEIxxxx)를 쓰려다
        # "Failed to load Python DLL" 오류가 나므로, 독립된 새 프로세스로 실행되도록 정리
        env = {k: v for k, v in os.environ.items() if not k.upper().startswith(('_PYI', '_MEIPASS'))}
        env['PYINSTALLER_RESET_ENVIRONMENT'] = '1'
        subprocess.Popen(['cmd', '/c', bat_path], cwd=os.path.dirname(exe_name), env=env, creationflags=subprocess.CREATE_NO_WINDOW)
        QApplication.quit()
        
    def apply_stylesheet(self):
        # 모던한 스타일시트 적용
        self.setStyleSheet("""
            QWidget {
                font-family: 'Segoe UI', 'Malgun Gothic', sans-serif;
                font-size: 10pt;
                background-color: #f5f7fa;
                color: #333333;
            }
            QPushButton {
                background-color: #ffffff;
                border: 1px solid #dcdfe6;
                border-radius: 4px;
                padding: 8px 16px;
                color: #606266;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #ecf5ff;
                color: #409eff;
                border: 1px solid #c6e2ff;
            }
            QPushButton:pressed {
                background-color: #ecf5ff;
                border: 1px solid #b3d8ff;
            }
            QPushButton:disabled {
                background-color: #f5f7fa;
                border: 1px solid #e4e7ed;
                color: #c0c4cc;
            }
            
            /* 특정 버튼 스타일링 */
            QPushButton#btn_load {
                background-color: #409eff;
                border: 1px solid #409eff;
                color: white;
            }
            QPushButton#btn_load:hover {
                background-color: #66b1ff;
                border: 1px solid #66b1ff;
            }
            
            QPushButton#btn_start {
                background-color: #67c23a;
                border: 1px solid #67c23a;
                color: white;
            }
            QPushButton#btn_start:hover {
                background-color: #85ce61;
                border: 1px solid #85ce61;
            }
            
            QPushButton#btn_cancel {
                background-color: #f56c6c;
                border: 1px solid #f56c6c;
                color: white;
            }
            QPushButton#btn_cancel:hover {
                background-color: #f78989;
                border: 1px solid #f78989;
            }

            QTableWidget {
                background-color: white;
                border: 1px solid #e4e7ed;
                border-radius: 4px;
                gridline-color: #ebeef5;
                selection-background-color: #ecf5ff;
                selection-color: #606266;
            }
            QHeaderView::section {
                background-color: #f5f7fa;
                border: none;
                border-bottom: 1px solid #ebeef5;
                border-right: 1px solid #ebeef5;
                padding: 6px;
                font-weight: bold;
                color: #909399;
            }
            
            QTextEdit {
                background-color: white;
                border: 1px solid #dcdfe6;
                border-radius: 4px;
                padding: 10px;
                font-family: 'Consolas', 'Courier New', monospace;
            }
            
            QLabel {
                font-weight: bold;
                color: #303133;
                margin-top: 10px;
                margin-bottom: 5px;
            }
        """)

    def init_ui(self):
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        layout = QVBoxLayout(main_widget)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        # 상단: 불러오기 버튼 및 설정
        top_layout = QHBoxLayout()
        top_layout.setSpacing(10)
        
        # 1. 시트 불러오기
        self.btn_load = QPushButton(" 시트 불러오기 (Load)")
        self.btn_load.setObjectName("btn_load") 
        self.btn_load.setCursor(Qt.PointingHandCursor)
        self.btn_load.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed) # [수정] 확장 정책
        self.btn_load.setFixedHeight(40) # 높이 통일
        self.btn_load.clicked.connect(self.load_tasks)
        top_layout.addWidget(self.btn_load, 1) # [수정] Stretch 1
        
        # 2. 작업 시작
        self.btn_start = QPushButton(" 작업 시작 (Start Ready)")
        self.btn_start.setObjectName("btn_start")
        self.btn_start.setCursor(Qt.PointingHandCursor)
        self.btn_start.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed) # [수정] 확장 정책
        self.btn_start.setFixedHeight(40) # 높이 통일
        self.btn_start.clicked.connect(self.start_automation)
        self.btn_start.setEnabled(False)
        top_layout.addWidget(self.btn_start, 1) # [수정] Stretch 1
        
        # 3. 예약 모드 (컨테이너)
        sched_frame = QFrame()
        sched_frame.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed) # [수정] 확장 정책
        sched_frame.setFixedHeight(40) # 높이 통일
        sched_frame.setStyleSheet("""
            QFrame {
                background-color: white;
                border: 1px solid #dcdfe6;
                border-radius: 4px;
                padding: 0px; 
            }
            QLabel {
                border: none;
                margin-left: 0px; 
                font-weight: bold;
                font-size: 10pt;
                margin-top: 0px;
                margin-bottom: 0px;
                color: #333333;
            }
        """)
        sched_layout = QHBoxLayout(sched_frame)
        sched_layout.setContentsMargins(0, 0, 0, 0) # 마진 0
        sched_layout.setSpacing(15) # [수정] 간격 넓힘 (5 -> 15)
        
        # 내부 컨텐츠 가운데 정렬
        sched_layout.addStretch(1)
        
        lbl_mode = QLabel("예약 모드") 
        sched_layout.addWidget(lbl_mode)
        
        # 버튼 영역
        btn_layout = QHBoxLayout()
        btn_layout.setSpacing(5) # [수정] 버튼 사이 간격 (0 -> 5)
        
        self.btn_sched_on = QPushButton("ON")
        self.btn_sched_on.setCursor(Qt.PointingHandCursor)
        self.btn_sched_on.setCheckable(True)
        self.btn_sched_on.setFixedSize(70, 30) # [수정] 너비 확대 (50 -> 70)
        self.btn_sched_on.clicked.connect(lambda: self.set_scheduler_mode(True))
        btn_layout.addWidget(self.btn_sched_on)
        
        self.btn_sched_off = QPushButton("OFF")
        self.btn_sched_off.setCursor(Qt.PointingHandCursor)
        self.btn_sched_off.setCheckable(True)
        self.btn_sched_off.setFixedSize(70, 30) # [수정] 너비 확대 (50 -> 70)
        self.btn_sched_off.clicked.connect(lambda: self.set_scheduler_mode(False))
        btn_layout.addWidget(self.btn_sched_off)
        
        sched_layout.addLayout(btn_layout)
        sched_layout.addStretch(1) 
        
        top_layout.addWidget(sched_frame, 1) # [수정] Stretch 1
        
        # 초기 상태 (비활성화)
        self.btn_sched_on.setEnabled(False)
        self.btn_sched_off.setEnabled(False)

        # 4. 예약 취소
        self.btn_cancel_res = QPushButton(" 예약 취소 (Cancel)")
        self.btn_cancel_res.setObjectName("btn_cancel")
        self.btn_cancel_res.setCursor(Qt.PointingHandCursor)
        self.btn_cancel_res.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed) # [수정] 확장 정책
        self.btn_cancel_res.setFixedHeight(40) # 높이 통일
        self.btn_cancel_res.clicked.connect(self.cancel_reservation)
        self.btn_cancel_res.setEnabled(True) 
        top_layout.addWidget(self.btn_cancel_res, 1) # [수정] Stretch 1
        
        # 5. 일정 달력
        self.btn_calendar = QPushButton(" 📅 일정 달력 (Calendar)")
        self.btn_calendar.setObjectName("btn_calendar")
        self.btn_calendar.setCursor(Qt.PointingHandCursor)
        self.btn_calendar.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed) 
        self.btn_calendar.setFixedHeight(40) 
        self.btn_calendar.setStyleSheet("background-color: #f39c12; color: white; font-weight: bold; border-radius: 4px; border: 1px solid #e67e22;")
        self.btn_calendar.clicked.connect(self.show_calendar)
        top_layout.addWidget(self.btn_calendar, 1) 
        
        layout.addLayout(top_layout)

        # 6. 사전 로그인 (브라우저 열기) 포트 설정
        port_layout = QHBoxLayout()
        port_layout.setSpacing(10)
        
        lbl_prelogin = QLabel("🔑 사전 로그인 (수동 브라우저 열기):")
        port_layout.addWidget(lbl_prelogin)
        
        lbl_id = QLabel("아이디:")
        port_layout.addWidget(lbl_id)
        
        self.combo_prep_id = QComboBox()
        self.combo_prep_id.setMinimumWidth(250)
        self.combo_prep_id.setEditable(True)
        self.combo_prep_id.currentIndexChanged.connect(self.on_prep_id_changed)
        port_layout.addWidget(self.combo_prep_id)
        
        lbl_port = QLabel("포트:")
        port_layout.addWidget(lbl_port)
        
        self.line_prep_port = QLineEdit("9222")
        self.line_prep_port.setFixedWidth(60)
        port_layout.addWidget(self.line_prep_port)
        
        self.btn_open_browser = QPushButton(" 브라우저 열기")
        self.btn_open_browser.setCursor(Qt.PointingHandCursor)
        self.btn_open_browser.setStyleSheet("background-color: #8e44ad; color: white; font-weight: bold; border-radius: 4px; padding: 5px 15px;")
        self.btn_open_browser.clicked.connect(self.open_prep_browser)
        port_layout.addWidget(self.btn_open_browser)
        
        self.lbl_profile_path = QLabel("")
        self.lbl_profile_path.setStyleSheet("color: #7f8c8d; font-size: 9pt;")
        port_layout.addWidget(self.lbl_profile_path)
        
        port_layout.addStretch()
        layout.addLayout(port_layout)

        # 사전 로그인 안내 줄: 프로그램을 켜면 바로 크롬을 띄우지 않고, 누구를 몇 명 할지 보여준 뒤 버튼을 눌러야 시작
        self.prelogin_bar = QFrame()
        self.prelogin_bar.setObjectName("prelogin_bar")
        self.prelogin_bar.setStyleSheet("QFrame#prelogin_bar { background-color: #fdf6ec; border: 1px solid #f5dab1; border-radius: 6px; }")
        bar_layout = QHBoxLayout(self.prelogin_bar)
        bar_layout.setContentsMargins(10, 6, 10, 6)
        self.lbl_prelogin_state = QLabel("")
        self.lbl_prelogin_state.setStyleSheet("font-size: 10pt; color: #b88230; font-weight: bold;")
        self.lbl_prelogin_state.setTextFormat(Qt.RichText)
        self.lbl_prelogin_state.setWordWrap(True)
        bar_layout.addWidget(self.lbl_prelogin_state, 1)
        self.prelogin_progress = QProgressBar()
        self.prelogin_progress.setFixedWidth(220)
        self.prelogin_progress.setFormat("%v / %m명")
        self.prelogin_progress.hide()
        bar_layout.addWidget(self.prelogin_progress)
        self.btn_prelogin_start = QPushButton("▶ 사전 로그인 시작")
        self.btn_prelogin_start.setCursor(Qt.PointingHandCursor)
        self.btn_prelogin_start.setStyleSheet("background-color: #e6a23c; color: white; font-weight: bold; border-radius: 4px; padding: 5px 14px;")
        self.btn_prelogin_start.clicked.connect(self.on_prelogin_start_clicked)
        bar_layout.addWidget(self.btn_prelogin_start)
        self.prelogin_bar.hide()
        layout.addWidget(self.prelogin_bar)
        
        # 메인: 스플리터
        splitter = QSplitter(Qt.Horizontal)
        splitter.setHandleWidth(2)
        splitter.setStyleSheet("QSplitter::handle { background-color: #dcdfe6; }")
        
        # 좌측 패널: 위(대기중), 아래(예약됨)
        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(0, 0, 10, 0)
        
        # 대기중인 작업 테이블
        ready_header_layout = QHBoxLayout()
        ready_header_layout.setContentsMargins(0, 0, 0, 0)
        lbl_ready = QLabel("⏳ 대기중인 작업 (Ready)")
        lbl_ready.setStyleSheet("font-size: 11pt; color: #409eff;")
        ready_header_layout.addWidget(lbl_ready)
        
        self.chk_all_ready = QCheckBox("전체선택")
        self.chk_all_ready.stateChanged.connect(lambda state: self.toggle_select_all(self.table_ready, state))
        ready_header_layout.addWidget(self.chk_all_ready)
        ready_header_layout.addStretch()

        # 일정 칸(J~M)에 기록된 에러 건수 (에러가 있을 때만 표시, 마우스를 올리면 목록)
        self.lbl_errors = QLabel("")
        self.lbl_errors.setStyleSheet("font-size: 10pt; color: #e74c3c; font-weight: bold;")
        # 캡챠 아이디 이름은 링크로 표시: 누르면 표에서 해당 행으로 이동
        self.lbl_errors.setTextFormat(Qt.RichText)
        self.lbl_errors.linkActivated.connect(self.jump_to_captcha_row)
        self.lbl_errors.hide()
        ready_header_layout.addWidget(self.lbl_errors)

        # 캡챠 경고가 있을 때만 표시: 해당 아이디의 사전 로그인 브라우저를 바로 열어줌
        self.btn_captcha_login = QPushButton("🔑 로그인하러 가기")
        self.btn_captcha_login.setCursor(Qt.PointingHandCursor)
        self.btn_captcha_login.setStyleSheet("background-color: #e74c3c; color: white; font-weight: bold; border-radius: 4px; padding: 3px 10px;")
        self.btn_captcha_login.clicked.connect(self.on_captcha_login_clicked)
        self.btn_captcha_login.hide()
        ready_header_layout.addWidget(self.btn_captcha_login)
        left_layout.addLayout(ready_header_layout)
        
        self.table_ready = QTableWidget()
        self.table_ready.setAlternatingRowColors(True)
        self.setup_table(self.table_ready, table_type="ready")
        left_layout.addWidget(self.table_ready, 1) # 스트레치 추가 (비율 1)
        
        # 예약된 작업 테이블
        res_header_layout = QHBoxLayout()
        res_header_layout.setContentsMargins(0, 15, 0, 0)
        lbl_res = QLabel("📅 예약된 작업 (Reserved)")
        lbl_res.setStyleSheet("font-size: 11pt; color: #67c23a;")
        res_header_layout.addWidget(lbl_res)
        
        self.chk_all_scheduled = QCheckBox("전체선택")
        self.chk_all_scheduled.stateChanged.connect(lambda state: self.toggle_select_all(self.table_scheduled, state))
        res_header_layout.addWidget(self.chk_all_scheduled)
        res_header_layout.addStretch()
        left_layout.addLayout(res_header_layout)
        
        self.table_scheduled = QTableWidget()
        self.table_scheduled.setAlternatingRowColors(True)
        self.setup_table(self.table_scheduled, table_type="scheduled")
        left_layout.addWidget(self.table_scheduled, 1) # 스트레치 추가 (비율 1 -> 위아래 동일 높이)
        
        splitter.addWidget(left_panel)
        
        # 우측: 스플리터 (로그 + 완료목록)
        right_splitter = QSplitter(Qt.Vertical)
        
        # 1. 로그창
        log_widget = QWidget()
        log_layout = QVBoxLayout(log_widget)
        log_layout.setContentsMargins(0, 0, 0, 0)
        
        lbl_log = QLabel("📝 작업 로그 (Logs)")
        log_layout.addWidget(lbl_log)
        
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.document().setMaximumBlockCount(5000) # [추가] 5000줄까지만 보관하여 메모리 누수 방지
        self.log_text.setStyleSheet("background-color: #2b2b2b; color: #f0f0f0; border-radius: 4px;") 
        log_layout.addWidget(self.log_text)
        
        right_splitter.addWidget(log_widget)
        
        # 2. 완료된 작업 목록 & 리셋
        comp_widget = QWidget()
        comp_layout = QVBoxLayout(comp_widget)
        comp_layout.setContentsMargins(0, 10, 0, 0)
        
        comp_header_layout = QHBoxLayout()
        comp_header_layout.setContentsMargins(0, 0, 0, 0)
        lbl_comp = QLabel("✅ 완료된 작업 (Completed - Reset to Ready)")
        lbl_comp.setStyleSheet("font-size: 11pt; color: #606266; font-weight: bold;")
        comp_header_layout.addWidget(lbl_comp)
        
        self.chk_all_comp = QCheckBox("전체선택")
        self.chk_all_comp.stateChanged.connect(lambda state: self.toggle_select_all(self.table_completed, state))
        comp_header_layout.addWidget(self.chk_all_comp)
        comp_header_layout.addStretch()
        comp_layout.addLayout(comp_header_layout)
        
        self.table_completed = QTableWidget()
        self.table_completed.setAlternatingRowColors(True)
        self.setup_table(self.table_completed, table_type="completed")
        comp_layout.addWidget(self.table_completed)
        
        self.btn_reset = QPushButton(" 선택한 작업 리셋 (Reset Task)")
        self.btn_reset.setCursor(Qt.PointingHandCursor)
        self.btn_reset.setStyleSheet("""
            padding: 8px; font-weight: bold; color: white;
            background-color: #e6a23c; border: 1px solid #e6a23c; border-radius: 4px;
        """)
        self.btn_reset.clicked.connect(self.reset_completed_tasks)
        comp_layout.addWidget(self.btn_reset)
        
        right_splitter.addWidget(comp_widget)
        
        # 비율 조정 (로그 : 완료 = 1:1 -> 좌측 패널과 높이 비슷하게)
        right_splitter.setSizes([450, 450]) 
        
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(10, 0, 0, 0)
        right_layout.addWidget(right_splitter)
        
        splitter.addWidget(right_panel)
        splitter.setSizes([1050, 450]) # 좌우 너비 조정 (좌측 패널을 더 넓게)
        
        layout.addWidget(splitter, 1) # 스트레치 1 추가 (하단 공백 제거)

        # 하단: 카페 세팅 바로가기
        link_label = QLabel('<a href="https://docs.google.com/spreadsheets/d/1LNB7mhszGpWRPrIIh7YZz0Rcdmx9EgFp7SRRFB2A87o/edit?gid=1044519412#gid=1044519412" style="color: #409eff; text-decoration: none; font-weight: bold;">카페세팅 바로가기 (Google Sheet)</a>')
        link_label.setOpenExternalLinks(True)
        link_label.setAlignment(Qt.AlignCenter)
        link_label.setStyleSheet("font-size: 11pt; margin-top: 5px; margin-bottom: 5px; padding: 5px;")
        layout.addWidget(link_label)
        
        self.scheduler_running = False
        # 사전 로그인 중 캡챠가 뜬 아이디 -> (확인 시각, 표시한 행, 단계) (로그인이 확인되면 지움)
        self.captcha_ids = {}
        # 수동 로그인 감시 스레드가 돌고 있는 아이디 (재시도마다 같은 브라우저에 감시 스레드가 중복으로 붙지 않게)
        self.login_watchers = set()
        # 스케줄러 대기를 깨우는 신호 ('사전 로그인 시작' 버튼)
        self.scheduler_wake = threading.Event()
        # 예약 실행/수동 실행/사전 로그인이 동시에 같은 작업·같은 브라우저(포트)를 쓰지 않도록 한 번에 하나만 실행
        self.task_run_lock = threading.Lock()

    def log(self, msg):
        # 로그 필터링: Traceback 등 불필요한 시스템 에러 메시지 숨기기
        msg_str = str(msg)
        
        # 만약 여러 줄로 분리된 에러라면 첫 줄 내지는 핵심만 남기기
        lines = msg_str.split('\n')
        filtered_lines = []
        
        # 차단할 키워드/패턴
        block_keywords = [
            "Traceback", "AttributeError", "selenium.common.exceptions",
            "urllib3.exceptions", "Stacktrace:", "GetHandleVerifier"
            # "Quota exceeded", "429", "RESOURCE_EXHAUSTED" -> 제한 원인 확인을 위해 주석 처리
        ]
        
        for raw_line in lines:
            line = raw_line.strip()
            if not line:
                continue
            
            # 원래 들여쓰기가 있는 줄 (Traceback의 코드 라인 등)은 필터링
            if raw_line.startswith("  ") or raw_line.startswith("\t"):
                continue
            
            # File "..." 형태나 ^ 가 시작되는 라인 등은 무조건 무시
            if line.startswith("File \"") or line.startswith("^") or line.startswith("line "):
                continue

            # 블록 키워드가 포함되어 있는지 확인
            is_blocked = any(bk in line for bk in block_keywords)
            if is_blocked:
                continue
                
            filtered_lines.append(line)
            
        if not filtered_lines:
            return
            
        # 여러 줄이면 합쳐서 출력 (필터링 된 결과만)
        final_msg = " ".join(filtered_lines)
        
        current_time = QDateTime.currentDateTime().toString("HH:mm:ss")
        self.log_text.append(f"[{current_time}] {final_msg}")
        
        sb = self.log_text.verticalScrollBar()
        sb.setValue(sb.maximum())


    def update_log_signal(self, msg):
        # 메인 스레드로 전달해주기 위해 connect된 signal emit
        if hasattr(self, 'update_log_signal_emit'):
             self.update_log_signal_emit(msg)
        pass 
        
    def on_table_click(self, row, col):
        # 순서 변경 로직 제거됨, 단순 선택만 처리 (필요시 사용)
        pass 

    def setup_table(self, table, table_type="ready"):
        if table_type == "completed":
            table.setColumnCount(9)
            table.setHorizontalHeaderLabels(["선택", "번호", "이름", "아이디", "포트", "카페명", "게시판", "마지막업로드", "리셋까지"])
        else:
            table.setColumnCount(9)
            table.setHorizontalHeaderLabels(["선택", "번호", "이름", "아이디", "포트", "카페명", "게시판", "업로드", "다음예약"])
            
        table.horizontalHeader().setStretchLastSection(True) # 우측 빈 공간 채우기 및 잘림 방지
        table.setSelectionBehavior(QAbstractItemView.SelectRows)
        table.cellClicked.connect(self.on_table_click) 
        table.cellDoubleClicked.connect(self.on_table_double_click)
        
        # Context Menu 설정
        table.setContextMenuPolicy(Qt.CustomContextMenu)
        table.customContextMenuRequested.connect(lambda pos, t=table: self.on_table_context_menu(pos, t))
        
        # 기본 정렬: 예약 = 캡챠 오류 → 다음 예약 가까운 순 / 완료 = 리셋까지 D-day 적은 순
        if table_type in ("scheduled", "completed"):
            table.horizontalHeader().setSortIndicator(8, Qt.AscendingOrder)

        # [추가] 정렬 기능 활성화
        table.setSortingEnabled(True)
        
        # 컬럼 너비 최적화 (가로 스크롤 방지 및 잘림 방지)
        table.setColumnWidth(0, 40)   # 선택
        table.setColumnWidth(1, 50)   # 번호
        table.setColumnWidth(2, 130)  # 이름 (짤림 방지)
        table.setColumnWidth(3, 100)  # 아이디
        table.setColumnWidth(4, 50)   # 포트
        table.setColumnWidth(5, 160)  # 카페명
        table.setColumnWidth(6, 140)  # 게시판
        if table_type == "completed":
            table.setColumnWidth(7, 130)  # 마지막업로드 (8번 리셋까지는 남은 공간 채움)
        else:
            table.setColumnWidth(7, 120)  # 업로드
            # 8번 다음예약은 setStretchLastSection(True)에 의해 남은 공간을 모두 채움

    def on_table_context_menu(self, pos, table):
        from PySide6.QtWidgets import QMenu
        
        item = table.itemAt(pos)
        if not item: return
        
        row = item.row()
        real_idx = table.item(row, 0).data(Qt.UserRole)
        
        menu = QMenu(self)
        
        action_cancel = None
        has_next_run = self.tasks[real_idx].get('next_run')
        if table == self.table_scheduled or (table == self.table_ready and has_next_run):
            action_cancel = menu.addAction("예약 취소 (Cancel Reservation)")
            
        action_complete = menu.addAction("강제 완료 처리 (Force Complete)")
        
        action = menu.exec(table.mapToGlobal(pos))
        
        if action_cancel and action == action_cancel:
            self.cancel_single_reservation(real_idx)
        elif action == action_complete:
            self.mark_task_completed(real_idx)

    def cancel_single_reservation(self, task_idx):
        task = self.tasks[task_idx]
        confirm = QMessageBox.question(self, "확인", f"[{task['name']}] 작업을 예약 취소하시겠습니까?\n(예약 날짜가 지워지고 대기 목록으로 이동합니다)")
        if confirm == QMessageBox.Yes:
            self.log(f">>> [{task['name']}] 예약 취소 진행 중...")
            # [수정] stage_index 전달
            self.sheet_mgr.update_date_manual(task['row_index'], "", task.get('id'), stage_index=task.get('current_stage_idx'), task_data=task)
            self.log(f"   완료. 목록을 갱신합니다.")
            self.load_tasks()

    def mark_task_completed(self, task_idx):
        task = self.tasks[task_idx]
        confirm = QMessageBox.question(self, "확인", f"[{task['name']}] 작업을 강제로 완료 처리하시겠습니까?\n(목록에서 사라지고 완료 목록으로 이동합니다)")
        if confirm == QMessageBox.Yes:
            self.log(f">>> [{task['name']}] 강제 완료 처리 중...")
            if self.sheet_mgr.force_complete_task(task['row_index'], task.get('id')):
                self.log(f"   성공. 목록을 갱신합니다.")
                self.load_tasks()
            else:
                self.log(f"   실패. 시트 접근 오류 등.")

    def refresh_order_list(self, items):
        self.order_list.clear()
        for item_text in items:
            self.order_list.addItem(QListWidgetItem(item_text))
            
    # on_table_click 중복 제거 (위에서 정의함)

    def on_table_double_click(self, row, col):
        sender = self.sender()
        if not sender: return
        
        # 8번 컬럼(다음예약) 체크 (인덱스 변경됨 7 -> 8)
        if col == 8:
            # 해당 테이블의 row에 매핑된 task 찾기
            task_idx = sender.item(row, 0).data(Qt.UserRole)
            if task_idx is not None and task_idx < len(self.tasks):
                task = self.tasks[task_idx]
                current_val = task.get('next_run', '')
                
                dlg = DatePickerDialog(current_val, self.tasks, self)
                if dlg.exec():
                    new_date = dlg.get_datetime_str()
                    
                    # 1. 메모리(Task) 업데이트
                    task['next_run'] = new_date
                    
                    # 2. 구글 시트 업데이트
                    self.log(f"[{task['name']}] 예약 시간 변경 중... ({new_date})")
                    # [수정] stage_index 및 task_data 전달하여 올바른 컬럼 업데이트 (API 호출 감소)
                    self.sheet_mgr.update_date_manual(task['row_index'], new_date, task.get('id'), stage_index=task.get('current_stage_idx'), task_data=task)
                    self.log(">>> 시트 업데이트 완료. (목록이 자동 이동됩니다)")
                    
                    # 리로드 (가장 확실)
                    self.load_tasks()

    def load_tasks(self):
        """구글 시트에서 작업 목록 불러오기 (비동기)"""
        self.log("구글 시트에서 작업을 불러오는 중입니다...")
        self.btn_load.setEnabled(False)
        
        # 스레드 생성 및 실행
        self.loader_thread = TaskLoaderThread(self.sheet_mgr)
        self.loader_thread.tasksLoaded.connect(self.on_tasks_loaded)
        self.loader_thread.errorOccurred.connect(self.on_load_error)
        self.loader_thread.start()

    def on_load_error(self, err_msg):
        self.log(f"작업 불러오기 실패: {err_msg}")
        self.btn_load.setEnabled(True)

    def on_tasks_loaded(self, tasks):
        from datetime import datetime # Moved import here for clarity, assuming it's not global
        try:
            self.tasks = tasks
            self.log(f"총 {len(self.tasks)}개의 작업을 불러왔습니다.")
            # 시트에서 지워진 아이디의 사전 로그인 캡챠 표시는 정리 (대시보드 경고/O1 목록에 계속 남지 않게)
            if self.tasks:
                sheet_ids = {t.get('id') for t in self.tasks}
                for uid in [u for u in self.captcha_ids if u not in sheet_ids]:
                    self.captcha_ids.pop(uid, None)
                    self.log(f"    [{uid}] 시트에서 지워진 아이디라 캡챠 표시를 해제했습니다.")

            ready_rows = []
            scheduled_rows = []
            completed_rows = []
            
            now = datetime.now()
            
            for i, task in enumerate(self.tasks):
                # 1. 완료된 작업 우선 분류
                if task.get('is_completed'):
                    completed_rows.append((i, task))
                    continue
                    
                # 2. 예약 vs 대기 분류
                is_ready = True
                nr_val = str(task.get('next_run', '')).strip()
                if nr_val:
                    try:
                        # 포맷 시도
                        try:
                            res_time = datetime.strptime(nr_val, "%Y-%m-%d %H:%M")
                        except:
                            res_time = datetime.strptime(nr_val, "%Y-%m-%d")
                        
                        if res_time > now:
                            is_ready = False
                    except:
                        pass # 포맷 에러는 Ready로 간주
                
                if is_ready:
                    ready_rows.append((i, task))
                else:
                    scheduled_rows.append((i, task))
            
            # ID 정렬 리스트 생성 (포트 매핑용 기준)
            self.all_prep_ids = sorted(list(set([t['id'] for t in self.tasks if t['id']])))
            
            # ID를 이름에 매핑 및 A열 번호(no) 매핑
            id_to_info = {}
            for t in self.tasks:
                if t['id'] and t['id'] not in id_to_info:
                    no_val = 0
                    try:
                        no_val = int(str(t.get('no', '0')).strip())
                    except:
                        no_val = 0
                    id_to_info[t['id']] = {'name': t.get('name', '이름없음'), 'no': no_val}

            # 사전 로그인 콤보박스 업데이트
            current_prep_data = self.combo_prep_id.currentData()
            self.combo_prep_id.blockSignals(True)
            self.combo_prep_id.clear()
            
            # 콤보박스 아이템용 리스트 생성 및 A열 기준 오름차순 정렬
            combo_items = []
            for uid in self.all_prep_ids:
                info = id_to_info[uid]
                display_text = f"[{info['no']}] {info['name']} ({uid})"
                combo_items.append((info['no'], display_text, uid))
                
            combo_items.sort(key=lambda x: x[0], reverse=False)
            
            for _, display_text, uid in combo_items:
                self.combo_prep_id.addItem(display_text, userData=uid)
                
            if current_prep_data in self.all_prep_ids:
                idx = self.combo_prep_id.findData(current_prep_data)
                if idx >= 0:
                     self.combo_prep_id.setCurrentIndex(idx)
            elif self.all_prep_ids:
                self.combo_prep_id.setCurrentIndex(0)
                self.on_prep_id_changed(0)
                
            self.combo_prep_id.blockSignals(False)

            # 테이블 채우기
            self.fill_table(self.table_ready, ready_rows, self.all_prep_ids)
            self.fill_table(self.table_scheduled, scheduled_rows, self.all_prep_ids)
            self.fill_table(self.table_completed, completed_rows, self.all_prep_ids)
                
            self.log(f"대기중: {len(ready_rows)}개, 예약됨: {len(scheduled_rows)}개, 완료됨: {len(completed_rows)}개 불러오기 완료.")
            self.update_error_summary()
            self.btn_start.setEnabled(True)
            self.btn_load.setEnabled(True)
            
            # [수정] 스케줄러 버튼 활성화 및 기본값 ON (자동 시작)
            self.btn_sched_on.setEnabled(True)
            self.btn_sched_off.setEnabled(True)
            
            # 스케줄러 기본값 ON (자동 시작 - 사용자 요청 복구)
            self.set_scheduler_mode(True)

            # 포트 번호 일괄 시트 업데이트 (백그라운드)
            port_updates = {}
            for t in self.tasks:
                if t['id'] in self.all_prep_ids:
                    port = get_port_for_id(t['id'])
                    port_updates[t['row_index']] = port
                    
            if port_updates:
                threading.Thread(target=self.sheet_mgr.update_ports_bulk, args=(port_updates,), daemon=True).start()

            
        except Exception as e:
            self.log(f"작업 목록 처리 중 오류: {e}")
            import traceback
            traceback.print_exc()
            self.btn_load.setEnabled(True)

    def update_error_summary(self):
        """대기중 표 제목 옆에 단계별 에러 건수를 빨간 글씨로 표시"""
        summary = getattr(self.sheet_mgr, 'error_summary', None) or {'counts': [], 'items': []}
        # 캡챠 에러는 아래에서 사람별로 따로 표시하므로 단계별 에러 건수에서는 뺌 (같은 건이 두 번 세지지 않게)
        captcha_items = [it for it in summary['items'] if "캡챠" in it[5]]
        counts = [0] * len(summary['counts'])
        # 등급 부족(등업 필요)도 따로 묶어서 보여줌
        grade_items = [it for it in summary['items'] if "등급 부족" in it[5]]
        for it in summary['items']:
            if not any(k in it[5] for k in ("캡챠", "등급 부족", "카페 미가입")) and 0 < it[0] <= len(counts):
                counts[it[0] - 1] += 1
        parts = [f"{i + 1}차 에러 ({c})" for i, c in enumerate(counts) if c]
        if grade_items:
            names = list(dict.fromkeys(f"{it[2]}({it[3]})" for it in grade_items))
            more = f" 외 {len(names) - 3}건" if len(names) > 3 else ""
            parts.insert(0, f"⬆ 등업 필요 ({len(names)}건): {', '.join(names[:3])}{more}")
        join_items = [it for it in summary['items'] if "카페 미가입" in it[5]]
        if join_items:
            names = list(dict.fromkeys(f"{it[2]}({it[3]})" for it in join_items))
            more = f" 외 {len(names) - 3}건" if len(names) > 3 else ""
            parts.insert(0, f"🚪 카페 가입 필요 ({len(names)}건): {', '.join(names[:3])}{more}")
        self._write_captcha_summary(captcha_items)
        # 캡챠(사전 로그인 + 업로드 실패)는 아이디 기준으로 한 사람당 한 번만, 이름을 바로 보여줌
        targets = self._captcha_login_ids()
        if targets:
            links = [f'<a href="{uid}" style="color:#c0392b;">{name or uid}</a>' for uid, name in targets[:3]]
            more = f" 외 {len(targets) - 3}명" if len(targets) > 3 else ""
            parts.insert(0, f"🔒 캡챠-수동로그인 필요 ({len(targets)}명): {', '.join(links)}{more}")
        self.btn_captcha_login.setVisible(bool(targets))
        # 버튼에도 누구인지 표시 (여러 명이면 첫 사람 외 N명, 누르면 목록에서 선택)
        if targets:
            first = targets[0][1] or targets[0][0]
            who = first if len(targets) == 1 else f"{first} 외 {len(targets) - 1}명"
            self.btn_captcha_login.setText(f"🔑 {who} 로그인하러 가기")
        if not parts:
            self.lbl_errors.hide()
            return
        self.lbl_errors.setText("⚠ " + "&nbsp;&nbsp;&nbsp;".join(parts))
        tip = [f"[캡챠] {uid} : 사전 로그인({flag[0]}) 중 캡챠 - 수동로그인 필요" for uid, flag in self.captcha_ids.items()]
        tip += [f"[{stage}차] {row}행 {name} / {cafe} / {board} : {msg}" for stage, row, name, cafe, board, msg in summary['items']]
        self.lbl_errors.setToolTip("\n".join(tip[:50]) + (f"\n... 외 {len(tip) - 50}건" if len(tip) > 50 else ""))
        self.lbl_errors.show()
        log_parts = [re.sub(r"<[^>]+>", "", p) for p in parts]
        self.log(f"⚠ 업로드 에러가 기록된 일정: {', '.join(log_parts)} (대기중 표 위 빨간 글씨에 마우스를 올리면 목록 확인)")

    def jump_to_captcha_row(self, uid):
        """캡챠 이름 링크를 누르면 대기중/예약 표에서 그 아이디의 캡챠 행을 선택하고 보이게 스크롤"""
        for table in (self.table_ready, self.table_scheduled):
            for r in range(table.rowCount()):
                id_item, res_item = table.item(r, 3), table.item(r, 8)
                if id_item and id_item.text() == uid and res_item and "캡챠" in res_item.text():
                    table.setFocus()
                    table.selectRow(r)
                    table.scrollToItem(id_item, QAbstractItemView.PositionAtCenter)
                    return

    def _captcha_login_ids(self):
        """수동 로그인이 필요한 (캡챠) 아이디 목록 [(uid, 이름)] - 사전 로그인 캡챠 + 업로드 캡챠 에러"""
        names = {}
        for t in getattr(self, 'tasks', []) or []:
            if t.get('id') and t['id'] not in names:
                names[t['id']] = t.get('name', '')
        uids = list(self.captcha_ids.keys())
        for t in getattr(self, 'tasks', []) or []:
            if t.get('id') and "캡챠" in t.get('error', '') and t['id'] not in uids:
                uids.append(t['id'])
        return [(uid, names.get(uid, '')) for uid in uids]

    def on_captcha_login_clicked(self):
        """캡챠 아이디의 사전 로그인 브라우저 열기 (여러 개면 메뉴에서 선택)"""
        targets = self._captcha_login_ids()
        if not targets:
            self.btn_captcha_login.hide()
            return
        if len(targets) == 1:
            self.open_login_for(targets[0][0])
            return
        menu = QMenu(self)
        for uid, name in targets:
            action = menu.addAction(f"{name} ({uid})" if name else uid)
            action.triggered.connect(lambda checked=False, u=uid: self.open_login_for(u))
        menu.exec(self.btn_captcha_login.mapToGlobal(self.btn_captcha_login.rect().bottomLeft()))

    def open_login_for(self, uid):
        """사전 로그인 콤보에서 해당 아이디를 선택하고 브라우저 열기"""
        idx = self.combo_prep_id.findData(uid)
        if idx < 0:
            QMessageBox.warning(self, "알림", f"사전 로그인 목록에서 아이디를 찾을 수 없습니다: {uid}")
            return
        self.combo_prep_id.setCurrentIndex(idx)
        self.on_prep_id_changed(idx)
        self.open_prep_browser()

    def _write_captcha_summary(self, captcha_items):
        """시트 O1에 'No.150 김가연(대현) 캡챠실패 (...)' 형식으로 캡챠 목록 기록 (메일 알림용, 백그라운드로 쓰기)"""
        tasks = getattr(self, 'tasks', [])
        by_row = {t['row_index']: t for t in tasks}
        lines = []
        # 업로드 캡챠 에러가 이미 기록된 아이디는 사전 로그인 캡챠로 한 번 더 쓰지 않음
        upload_ids = {by_row.get(row, {}).get('id') for _, row, *_ in captcha_items}
        for uid, flag in self.captcha_ids.items():
            if uid in upload_ids:
                continue
            # 저장해둔 행 번호는 시트 행이 바뀌면 다른 사람을 가리킬 수 있으므로 아이디가 맞을 때만 사용
            t = by_row.get(flag[1], {})
            if t.get('id') != uid:
                t = next((t for t in tasks if t.get('id') == uid), {})
            lines.append(f"No.{t.get('no', '?')} {t.get('name', uid)} 캡챠실패 (사전 로그인 {flag[0]})")
        for stage, row, name, cafe, board, msg in captcha_items:
            lines.append(f"No.{by_row.get(row, {}).get('no', '?')} {name} 캡챠실패 ({stage}차 업로드)")
        text = f"캡챠 실패 ({len(lines)})\n" + "\n".join(lines) if lines else "캡챠 실패 (0)"
        threading.Thread(target=self.sheet_mgr.update_captcha_summary, args=(text,), daemon=True).start()

    def reset_completed_tasks(self):
        """완료된 작업을 선택하여 리셋"""
        selected_real_indices = []
        
        for r in range(self.table_completed.rowCount()):
            if self._is_row_checked(self.table_completed, r):
                real_idx = self.table_completed.item(r, 0).data(Qt.UserRole)
                selected_real_indices.append(real_idx)
        
        if not selected_real_indices:
            QMessageBox.warning(self, "알림", "리셋할 완료된 작업을 선택해주세요.")
            return
            
        confirm = QMessageBox.question(self, "확인", f"선택한 {len(selected_real_indices)}개 작업을 리셋하시겠습니까?\n(업로드 횟수가 초기화됩니다)")
        if confirm != QMessageBox.Yes:
            return
            
        self.log(">>> 작업 리셋 중...")
        for idx in selected_real_indices:
            task = self.tasks[idx]
            # ID를 함께 전달하여 행 검증 및 재검색 유도
            if self.sheet_mgr.reset_task(task['row_index'], task.get('id')):
                self.log(f"   [{task['name']}] 리셋 완료")
            else:
                self.log(f"   [{task['name']}] 리셋 실패")
                
        # 자동 등 새로고침
        self.load_tasks()

    def toggle_select_all(self, table, state):
        for r in range(table.rowCount()):
            widget = table.cellWidget(r, 0)
            if widget:
                chk = widget.findChild(QCheckBox)
                if chk:
                    # Qt.Checked is 2, Qt.Unchecked is 0
                    chk.setChecked(state == 2)

    def _is_row_checked(self, table, row):
        """셀 위젯에서 체크박스 상태 읽기"""
        widget = table.cellWidget(row, 0)
        if widget:
            cb = widget.findChild(QCheckBox)
            if cb:
                return cb.isChecked()
        return False

    def fill_table(self, table, rows_with_index, all_ids=None):
        from datetime import datetime
        table.setSortingEnabled(False)
        table.clearContents()
        table.setRowCount(0)
        table.setRowCount(len(rows_with_index))
        # [추가] 수동으로 수직 헤더 라벨 리셋 (1, 2, 3...)
        table.setVerticalHeaderLabels([str(i+1) for i in range(len(rows_with_index))])
        
        for r, (real_idx, task) in enumerate(rows_with_index):
            try:
                # 중앙 정렬된 체크박스 위젯 생성
                chk_widget = QWidget()
                chk_layout = QHBoxLayout(chk_widget)
                chk_layout.setContentsMargins(0, 0, 0, 0)
                chk_layout.setAlignment(Qt.AlignCenter)
                chk_box = QCheckBox()
                chk_layout.addWidget(chk_box)
                table.setCellWidget(r, 0, chk_widget)
                
                # 데이터 저장용 hidden item (UserRole에 real_idx 저장)
                data_item = QTableWidgetItem()
                data_item.setData(Qt.UserRole, real_idx)
                table.setItem(r, 0, data_item)
                
                no_val = str(task.get('no', '')).strip()
                item_no = QTableWidgetItem()
                try:
                    item_no.setData(Qt.EditRole, int(no_val))
                except ValueError:
                    item_no.setData(Qt.EditRole, no_val)
                item_no.setTextAlignment(Qt.AlignCenter)
                table.setItem(r, 1, item_no)
                
                item_name = QTableWidgetItem(task['name'])
                item_name.setTextAlignment(Qt.AlignCenter)
                table.setItem(r, 2, item_name)
                
                # ID 및 Port 계산
                uid = task['id']
                
                item_id = QTableWidgetItem(uid)
                item_id.setTextAlignment(Qt.AlignCenter)
                table.setItem(r, 3, item_id)
                
                port_str = "-"
                if all_ids and uid in all_ids:
                    port_str = str(get_port_for_id(uid))
                item_port = QTableWidgetItem(port_str)
                item_port.setTextAlignment(Qt.AlignCenter)
                table.setItem(r, 4, item_port)
                
                item_cafe = QTableWidgetItem(task['cafe_name'])
                item_cafe.setTextAlignment(Qt.AlignCenter)
                table.setItem(r, 5, item_cafe)

                item_board = QTableWidgetItem(task['board_name'])
                item_board.setTextAlignment(Qt.AlignCenter)
                table.setItem(r, 6, item_board)

                if table == self.table_completed:
                    # 7. 마지막 업로드 일자 (시트의 '완료' 셀에 기록된 날짜 중 가장 최근)
                    item_last = QTableWidgetItem(task.get('last_upload') or "-")
                    item_last.setTextAlignment(Qt.AlignCenter)
                    table.setItem(r, 7, item_last)

                    # 8. 자동 리셋까지 남은 일수 (마지막 업로드 + AUTO_RESET_DAYS)
                    text, sort_key = reset_countdown(task.get('last_upload', ''), task.get('remain_count'))
                    item_reset = SortableItem(text, sort_key)
                    item_reset.setTextAlignment(Qt.AlignCenter)
                    if sort_key is not None and sort_key <= 7:
                        item_reset.setForeground(QColor("#e67e22" if sort_key > 0 else "#e74c3c"))
                    table.setItem(r, 8, item_reset)
                    continue

                # 7. 업로드 (남은 주기 표시)
                p_str = task['period']
                display_period = "-"
                
                if table == self.table_ready:
                    # 대기중 -> 전체 표시
                    display_period = p_str
                else:
                    # 예약됨(또는 완료) -> 현재 스테이지 표시
                    period_list = []
                    if "," in p_str:
                        period_list = [p.strip() for p in p_str.split(',')]
                    else:
                        period_list = [p_str.strip()]
                        
                    stage_idx = task.get('current_stage_idx', 0)
                    
                    if 0 <= stage_idx < len(period_list):
                         display_period = period_list[stage_idx]
                    else:
                         display_period = p_str if p_str else "완료/빈값"
                
                if not display_period: display_period = "-"
                
                # [추가] 파일 존재 여부 체크 (빨간색 표시)
                file_exists = task.get('file_exists', True)
                missing_files_str = task.get('missing_files_str', '')
                
                if not file_exists:
                    if missing_files_str:
                        display_period += f" ({missing_files_str} 없음!)"
                    else:
                        display_period += " (파일없음!)"
                
                item_period = QTableWidgetItem(display_period)
                item_period.setTextAlignment(Qt.AlignCenter)
                
                if not file_exists:
                    item_period.setForeground(QColor("#ffffff")) # 글자색 흰색
                    item_period.setBackground(QColor("#e74c3c")) # 배경색 빨간색으로 강력하게 표시
                    font = item_period.font()
                    font.setBold(True)
                    item_period.setFont(font)
                    
                table.setItem(r, 7, item_period)

                # 8. 다음 예약
                next_run_str = task['next_run']
                captcha_flag = self.captcha_ids.get(uid)
                is_captcha = "캡챠" in task.get('error', '') or bool(captcha_flag and not task.get('error'))

                # 정렬 키: 캡챠 오류 먼저 → 다음 예약(업로드) 시각이 가까운 순
                run_ts = float('inf')
                for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
                    try:
                        run_ts = datetime.strptime(str(next_run_str).strip(), fmt).timestamp()
                        break
                    except (ValueError, TypeError):
                        pass
                item_res = SortableItem(next_run_str, (0 if is_captcha else 1, run_ts))
                item_res.setTextAlignment(Qt.AlignCenter)

                # 캡챠로 업로드하지 못한 일정 / 사전 로그인에서 캡챠가 뜬 아이디는 빨간 배경으로 눈에 띄게 표시
                if is_captcha:
                    if task.get('error'):
                        # 긴 에러 문구 대신 짧게 (전체 내용은 툴팁), 에러 시각만 남김
                        m = re.search(r"에러\(([^)]*)\)", task['error'])
                        text = f"🔒 캡챠-수동로그인 필요 ({m.group(1)})" if m else "🔒 캡챠-수동로그인 필요"
                    else:
                        text = f"🔒 캡챠-수동로그인 필요 (예약 {next_run_str})"
                        item_res.setToolTip(f"사전 로그인({captcha_flag[0]}) 중 캡챠(자동입력 방지)가 떠서 자동 로그인 불가.\n"
                                            f"'사전 로그인 → 브라우저 열기'로 직접 로그인('로그인 상태 유지' 체크)해주세요.")
                    item_res.setText(text)
                    if task.get('error'):
                        item_res.setToolTip(task['error'])
                    item_res.setForeground(QColor("#ffffff"))
                    item_res.setBackground(QColor("#e74c3c"))
                    font = item_res.font()
                    font.setBold(True)
                    item_res.setFont(font)
                    # 누구인지 바로 보이게 이름 칸도 빨간 굵은 글씨
                    item_name.setText(f"🔒 {task['name']}")
                    item_name.setForeground(QColor("#e74c3c"))
                    item_name.setFont(font)
                # 등급이 모자라 못 올린 일정: '등업 필요 + 필요한 등급'으로 짧게 (네이버 안내 전체는 툴팁)
                elif "등급 부족" in task.get('error', ''):
                    m = re.search(r"등급 부족:\s*(.+?)\s*등급이\s*되시면", task['error'])
                    cur = re.search(r"현재 등급:\s*([^)]+)\)", task['error'])
                    text = "⬆ 등업 필요"
                    if m:
                        text += f": {m.group(1)}" + (f" (현재 {cur.group(1).strip()})" if cur else "")
                    item_res.setText(text)
                    item_res.setToolTip(task['error'])
                    item_res.setForeground(QColor("#ffffff"))
                    item_res.setBackground(QColor("#e67e22"))
                    font = item_res.font()
                    font.setBold(True)
                    item_res.setFont(font)
                # 카페 회원이 아니라 못 올린 일정
                elif "카페 미가입" in task.get('error', ''):
                    item_res.setText("🚪 카페 가입 승인 대기 중" if "승인 대기" in task['error'] else "🚪 카페 가입 필요")
                    item_res.setToolTip(task['error'])
                    item_res.setForeground(QColor("#ffffff"))
                    item_res.setBackground(QColor("#e67e22"))
                    font = item_res.font()
                    font.setBold(True)
                    item_res.setFont(font)
                # 에러가 기록된 일정은 빨간 글씨로 에러 내용 표시
                elif task.get('error'):
                    item_res.setText(task['error'].replace("\n", " "))
                    item_res.setToolTip(task['error'])
                    item_res.setForeground(QColor("#e74c3c"))
                    font = item_res.font()
                    font.setBold(True)
                    item_res.setFont(font)
                # 예약 테이블인 경우 꾸미기
                elif table == self.table_scheduled and next_run_str:
                    item_res.setText(f"[예약됨] {next_run_str}")
                    # 형광색 대신 편안한 초록색으로 변경 (#27ae60)
                    item_res.setForeground(QColor("#27ae60")) 
                    font = item_res.font()
                    font.setBold(True)
                    item_res.setFont(font)
                    
                table.setItem(r, 8, item_res)
            except Exception as e:
                print(f"Error filling row {r}: {e}")
                continue
            
        table.setSortingEnabled(True)

    def set_scheduler_mode(self, is_on):
        """예약 모드 ON/OFF 설정"""
        if is_on:
            if not self.scheduler_running:
                self.log(">>> [예약 모드 ON] 스케줄러를 활성화합니다. (설정된 PC 한대에서만 사용하세요)")
                self.scheduler_running = True
                
                # 기존 스레드가 살아있다면 새로 띄우지 않음 (중복 방지)
                if not hasattr(self, 'scheduler_thread') or not self.scheduler_thread.is_alive():
                    self.scheduler_thread = threading.Thread(target=self.run_scheduler)
                    self.scheduler_thread.daemon = True # 데몬 스레드로 설정하여 메인 프로세스 종료시 함께 종료
                    self.scheduler_thread.start()
            
            # 스타일: ON=Green, OFF=Default
            self.btn_sched_on.setChecked(True)
            self.btn_sched_off.setChecked(False)
            self.btn_sched_on.setStyleSheet("background-color: #2ecc71; color: white; border: 1px solid #2ecc71; font-weight: bold;")
            self.btn_sched_off.setStyleSheet("background-color: #f0f2f5; color: #606266; border: 1px solid #dcdfe6;")
            
        else:
            if self.scheduler_running:
                self.log(">>> [예약 모드 OFF] 스케줄러를 중지합니다.")
                self.scheduler_running = False
                # 스레드는 루프 플래그 확인 후 종료됨
            
            # 스타일: ON=Default, OFF=Red
            self.btn_sched_on.setChecked(False)
            self.btn_sched_off.setChecked(True)
            self.btn_sched_on.setStyleSheet("background-color: #f0f2f5; color: #606266; border: 1px solid #dcdfe6;")
            self.btn_sched_off.setStyleSheet("background-color: #ff4d4f; color: white; border: 1px solid #ff4d4f; font-weight: bold;")

    # def toggle_scheduler(self): ... (Removed)

    def cancel_reservation(self):
        """선택한 예약된 작업의 날짜를 지워서 예약을 취소함"""
        selected_real_indices = []
        
        # 예약된 작업 테이블에서 체크된 것만 대상
        for r in range(self.table_scheduled.rowCount()):
            if self._is_row_checked(self.table_scheduled, r):
                real_idx = self.table_scheduled.item(r, 0).data(Qt.UserRole)
                selected_real_indices.append(real_idx)
                
        # 대기 작업 테이블에서도 체크된 것 중 예약 정보가 있는 것 포함 (시간이 지나 대기로 넘어온 예약들)
        for r in range(self.table_ready.rowCount()):
            if self._is_row_checked(self.table_ready, r):
                real_idx = self.table_ready.item(r, 0).data(Qt.UserRole)
                if self.tasks[real_idx].get('next_run'):
                    selected_real_indices.append(real_idx)
        
        if not selected_real_indices:
            QMessageBox.warning(self, "알림", "취소할 예약 작업을 선택해주세요.")
            return

        idx_str = ", ".join([str(self.tasks[i]['row_index']) for i in selected_real_indices])
        confirm = QMessageBox.question(self, "확인", f"선택한 {len(selected_real_indices)}개 작업의 예약을 취소하시겠습니까?\n(시트의 날짜가 지워집니다)")
        
        if confirm == QMessageBox.Yes:
            self.log(f">>> 예약 취소 시작 ({len(selected_real_indices)}개)...")
            
            # 역순으로 지워야 인덱스가 꼬이지 않음 (테이블에서 제거할 때)
            # 하지만 여기서는 selected_real_indices를 task index로 가지고 있으므로,
            # 테이블의 row를 찾아서 지워야 함.
            # 간편하게: 여기서는 Task 메모리/시트 업데이트 후, '화면'만 reload 하는게 제일 안전하지만
            # "Reload without API Call"을 구현하거나, 
            # 그냥 간단히 reload_tasks() 호출 (API 비용이 들지만 안전함)
            # 사용자 요청: "예약 취소버튼도 있음 좋을듯 해" -> 기능 구현은 되었으나
            # "reload"는 깜빡임이 있음.
            # 여기서는 UI 업데이트 로직을 추가하지 않고 load_tasks()를 호출하되, 
            # load_tasks()가 너무 느리다면 최적화 고려.
             
            for i in selected_real_indices:
                task = self.tasks[i]
                task['next_run'] = "" 
                # [수정] stage_index 전달
                self.sheet_mgr.update_date_manual(task['row_index'], "", task.get('id'), stage_index=task.get('current_stage_idx'), task_data=task)
                self.log(f"   [{task['name']}] 예약 취소 완료")
                QApplication.processEvents() # Prevent GUI freeze and rendering glitches
            
            # 리스트 갱신 (전체 다시 로드)
            self.load_tasks() 
            self.log(">>> 모든 취소 완료 및 목록 갱신됨")

    def run_scheduler(self):
        import time, random
        from datetime import datetime
        
        current_bot = None
        current_user_id = None
        
        while self.scheduler_running:
            # 매 루프마다 시트에서 최신 데이터 로드 (GUI와 별개로 백그라운드 데이터)
            try:
                # self.update_log_signal("스케줄러: 백그라운드 확인 중...")
                latest_tasks = self.sheet_mgr.get_tasks()
            except Exception as e:
                self.update_log_signal(f"스케줄러 데이터 로드 실패: {e}")
                time.sleep(60)
                continue

            # [추가] 완료 후 오래된 작업 자동 리셋 → 1차부터 재예약
            try:
                if self.auto_reset_old_completed(latest_tasks):
                    from PySide6.QtCore import QMetaObject, Qt
                    latest_tasks = self.sheet_mgr.get_tasks()
                    QMetaObject.invokeMethod(self, "load_tasks", Qt.QueuedConnection)
            except Exception as e:
                self.update_log_signal(f"자동 리셋 확인 중 오류: {e}")

            now = datetime.now()
            target_tasks = []
            deferred_keys = set() # 재시도 대기 중인 작업 (사전 로그인이 '업로드할 작업 있음'으로 멈추지 않게 제외)

            # 예약 체크
            for task in latest_tasks:
                if not task['next_run']: continue
                
                try:
                    try:
                        res_time = datetime.strptime(task['next_run'], "%Y-%m-%d %H:%M")
                    except:
                        res_time = datetime.strptime(task['next_run'], "%Y-%m-%d")
                        
                    # time_diff = (now - res_time).total_seconds()
                    # self.update_log_signal(f"DEBUG: [{task['name']}] 예정: {res_time}, 현재: {now}, 차이: {time_diff:.1f}초")

                    if res_time <= now:
                        # 실패 후 재시도 대기 중이면 정해진 시각까지 건너뜀
                        retry_at = getattr(self, 'task_retry_after', {}).get(f"{task.get('id', '')}_{task.get('row_index', '')}")
                        if retry_at and now < retry_at:
                            deferred_keys.add(id(task))
                            continue
                        target_tasks.append(task)
                        self.update_log_signal(f"-> 실행 대상 발견: {task['name']} ({task['next_run']})")
                except Exception as e:
                    self.update_log_signal(f"[{task['name']}] 날짜 파싱 오류: {task['next_run']} - {e}")
                    pass

            if target_tasks:
                with self.task_run_lock:
                    self.update_log_signal(f"예약된 작업 {len(target_tasks)}개를 발견했습니다. 시트 최신 데이터 기반으로 처리합니다.")
                
                    # ID별 포트 할당을 위해 전체 ID 목록 생성
                    all_ids = sorted(list(set([t['id'] for t in latest_tasks if t['id']])))
                
                    for task in target_tasks:
                        if not self.scheduler_running: break
                    
                        uid = task['id']
                    
                        try:
                            uid = task['id']
                        
                            # 브라우저 전환 필요 여부 확인
                            if current_bot is None or current_user_id != uid:
                                if current_bot:
                                    try:
                                        current_bot.close_browser()
                                    except:
                                        pass
                                    self._note_browser_closed(current_user_id)
                                    current_bot = None
                                    current_user_id = None

                                # 직전에 다른 아이디의 크롬을 닫았으면 잠깐 쉬고 염 (이상 감지 방지)
                                self._wait_before_upload_switch(uid)
                                if not self.scheduler_running: break

                                # 새 브라우저 설정
                                port = get_port_for_id(uid)
                                
                                # 공유 폴더 충돌 방지를 위해 로컬 사용자 폴더 내에 크롬 프로필 생성
                                profile_dir = get_profile_dir(uid)
                            
                                self.update_log_signal(f"브라우저 실행 (ID: {uid}, Port: {port})")
                                current_bot = NaverCafeBot()
                                current_bot.start_browser(port=port, profile_dir=profile_dir)
                                current_user_id = uid
                        
                            # 랜덤 지연 제거 (즉시 실행)
                            self.update_log_signal(f"[{task['name']}] 작업을 시작합니다.")
                        
                            if not self.scheduler_running: break

                            # 태스크 실행 (객체 전달)
                            self.process_single_task(current_bot, task)

                        except Exception as e:
                            error_msg = f"작업 중 오류 발생: {e}"
                            self.handle_task_error(task, error_msg)
                            # 에러 발생 시 현재 브라우저 세션 초기화 (좀비 세션 방지)
                            if current_bot:
                                try:
                                    current_bot.close_browser()
                                except:
                                    pass
                                self._note_browser_closed(current_user_id)
                                current_bot = None
                                current_user_id = None

                    if current_bot:
                        try:
                            current_bot.close_browser()
                        except:
                            pass
                        self._note_browser_closed(current_user_id)
                        current_bot = None
                        current_user_id = None
                
                    # 작업 완료 후 UI 갱신 요청
                    from PySide6.QtCore import QMetaObject, Qt
                    QMetaObject.invokeMethod(self, "load_tasks", Qt.QueuedConnection)

            # [추가] 하루 안에 업로드 예정인 아이디는 미리 사전 로그인 상태 확인/로그인
            try:
                with self.task_run_lock:
                    self.prelogin_upcoming([t for t in latest_tasks if id(t) not in deferred_keys])
            except Exception as e:
                self.update_log_signal(f"사전 로그인 확인 중 오류: {e}")

            # [세션 유지] 새벽 시간대에 모든 아이디의 로그인 세션을 하루 한 번 갱신
            try:
                with self.task_run_lock:
                    self.keep_sessions_alive([t for t in latest_tasks if id(t) not in deferred_keys])
            except Exception as e:
                self.update_log_signal(f"세션 유지 확인 중 오류: {e}")

            # 주기적 대기 (60초 - 구글 API 할당량 초과 방지). '사전 로그인 시작' 버튼을 누르면 바로 깨어남
            self.scheduler_wake.wait(60)
            self.scheduler_wake.clear()
                


    def show_alert(self, key, title, msg):
        """스레드에서 보낸 알림을 비모달 팝업으로 표시 (스케줄러를 막지 않도록).
        같은 key(아이디)의 팝업이 이미 떠 있으면 새로 띄우지 않고 내용만 바꿈 (재시도마다 팝업이 쌓이지 않게)"""
        if not hasattr(self, 'alert_boxes'):
            self.alert_boxes = {}
        box = self.alert_boxes.get(key)
        if box is not None:
            box.setWindowTitle(title)
            box.setText(msg)
            box.raise_()
            box.activateWindow()
            return
        box = QMessageBox(QMessageBox.Warning, title, msg, QMessageBox.Ok, self)
        box.setModal(False)
        box.setAttribute(Qt.WA_DeleteOnClose)
        self.alert_boxes[key] = box
        box.destroyed.connect(lambda *_: self.alert_boxes.pop(key, None))
        box.show()
        box.raise_()
        box.activateWindow()

    def prelogin_upcoming(self, tasks):
        """업로드 예정 PRELOGIN_AHEAD_HOURS시간 이내인 아이디의 브라우저를 미리 열어 로그인 상태 확인.
        로그아웃 상태면 시트의 비밀번호로 자동 로그인(로그인 상태 유지 체크)을 시도하고,
        실패하면(캡챠 등) 브라우저를 로그인 화면에 띄워둔 채 사용자에게 알림."""
        from datetime import datetime, timedelta

        now = datetime.now()
        if not hasattr(self, 'prelogin_checked'):
            self.prelogin_checked = {} # uid -> 마지막 확인 시각

        def parse_time(task):
            try:
                return datetime.strptime(task['next_run'], "%Y-%m-%d %H:%M")
            except:
                try:
                    return datetime.strptime(task['next_run'], "%Y-%m-%d")
                except:
                    return None

        # 아이디별 가장 가까운 예정 작업 (업로드 PRELOGIN_SKIP_MIN분 이내인 아이디는 업로드 때 로그인하므로 제외)
        upcoming = {}
        run_times = []
        for task in tasks:
            if not task.get('next_run'):
                continue
            res_time = parse_time(task)
            if not res_time:
                continue
            run_times.append(res_time)
            uid = task.get('id')
            if uid and now + timedelta(minutes=PRELOGIN_SKIP_MIN) < res_time <= now + timedelta(hours=PRELOGIN_AHEAD_HOURS):
                if uid not in upcoming or res_time < upcoming[uid][0]:
                    upcoming[uid] = (res_time, task)

        # 이번에 확인할 아이디 (재확인 간격이 지난 아이디만)
        pending = []
        for uid, (res_time, task) in sorted(upcoming.items(), key=lambda x: x[1][0]):
            last = self.prelogin_checked.get(uid)
            if last and now - last < timedelta(hours=PRELOGIN_RECHECK_HOURS):
                continue
            # 프로그램을 다시 켜도 최근에 로그인이 확인된 아이디는 다시 열지 않음 (켤 때마다 전부 몰아서 확인하지 않게)
            touched = self._last_session_touch(uid)
            if touched and now - touched < timedelta(hours=PRELOGIN_RECHECK_HOURS) and uid not in self.captcha_ids:
                continue
            pending.append((uid, res_time, task))

        batch = getattr(self, 'prelogin_batch', None)
        # 업로드/직접 로그인 등으로 그사이 로그인이 확인된 아이디는 진행 결과를 '로그인 유지'로 채움
        if batch and batch.get('mode') in ('run', 'done'):
            for item in batch['items']:
                u = item[0]
                touched, checked = self._last_session_touch(u), self.prelogin_checked.get(u)
                if (touched and batch['results'].get(u) not in ('ok', 'auto') and u not in self.captcha_ids
                        and (checked is None or touched >= checked)):
                    batch['results'][u] = 'ok'
                    if batch.get('mode') == 'done':
                        self._emit_prelogin_state()
        if not pending:
            # 진행하던 묶음이 다 끝났으면 결과를 보여줌
            if batch and batch.get('mode') == 'run':
                batch['mode'] = 'done'
                batch['current'] = ""
                self._emit_prelogin_state()
            elif batch and batch.get('mode') == 'ask':
                self.prelogin_batch = None
                self._emit_prelogin_state()
            return

        # 프로그램을 켠 뒤 사용자가 '사전 로그인 시작'을 누르기 전에는 크롬을 띄우지 않고 대상만 보여줌
        if not getattr(self, 'prelogin_approved', False):
            self.prelogin_batch = {'mode': 'ask', 'items': [(uid, task.get('name') or uid, rt.strftime("%m-%d %H:%M")) for uid, rt, task in pending]}
            self._emit_prelogin_state()
            return

        # 진행 묶음 (진행 중에 새로 대상이 생기면 같은 묶음에 더함)
        if not batch or batch.get('mode') != 'run':
            batch = self.prelogin_batch = {'mode': 'run', 'items': [], 'results': {}, 'current': ""}
        known = {it[0] for it in batch['items']}
        for uid, rt, task in pending:
            if uid not in known:
                batch['items'].append((uid, task.get('name') or uid, rt.strftime("%m-%d %H:%M")))
            else:
                batch['results'].pop(uid, None) # 다시 확인하는 아이디 (캡챠 재확인 등)
        self._emit_prelogin_state()

        # [이상 감지 방지] 한 번에 한 아이디만 처리하고 돌아감. 다음 아이디는 PRELOGIN_ID_GAP_SEC 뒤 (기다리는 동안 업로드는 그대로 실행)
        if not self.scheduler_running:
            return
        # 업로드 시간이 된 작업이 생기면 사전 로그인은 멈추고 업로드 먼저 (다음 루프에서 이어서 진행)
        # 사전 로그인 한 명은 자동 로그인 대기 + 둘러보기까지 최대 십몇 분 걸리므로, 업로드가 곧 있으면 새로 시작하지 않음 (업로드가 밀리지 않게)
        guard = datetime.now() + timedelta(minutes=PRELOGIN_UPLOAD_GUARD_MIN)
        if any(t <= guard for t in run_times):
            if batch.get('current') != "(업로드 먼저 진행 - 끝나면 이어서 진행)":
                self.update_log_signal(f"    [사전 로그인] {PRELOGIN_UPLOAD_GUARD_MIN}분 안에 업로드할 작업이 있어 사전 로그인을 잠시 멈춥니다.")
            batch['current'] = "(업로드 먼저 진행 - 끝나면 이어서 진행)"
            self._emit_prelogin_state()
            return
        wait = self._switch_wait_left()
        if wait > 0:
            nxt = (datetime.now() + timedelta(seconds=wait)).strftime("%H:%M")
            batch['current'] = (f"다음 아이디는 {nxt}쯤 (이상 감지 방지: 아이디 사이 "
                                f"{PRELOGIN_ID_GAP_SEC[0] // 60}~{PRELOGIN_ID_GAP_SEC[1] // 60}분 간격)")
            self._emit_prelogin_state()
            return
        uid, res_time, task = pending[0]
        self.prelogin_checked[uid] = now
        batch['current'] = task.get('name') or uid
        self._emit_prelogin_state()
        touch_url = None
        try:
            touch_url = self.sheet_mgr.get_cafe_url(task.get('cafe_name', '')) if task.get('cafe_name') else None
        except Exception:
            pass
        batch['results'][uid] = self._prelogin_one(uid, task, res_time.strftime("%m-%d %H:%M"), touch_url=touch_url)
        batch['current'] = ""
        self._emit_prelogin_state()

    def _emit_prelogin_state(self):
        """사전 로그인 상태를 대시보드로 보냄 (스케줄러 스레드 -> 메인 스레드)"""
        import copy
        state = copy.deepcopy(getattr(self, 'prelogin_batch', None))
        if hasattr(self, 'prelogin_state_signal'):
            self.prelogin_state_signal(state)

    def on_prelogin_state(self, state):
        """사전 로그인 안내 줄 갱신 (메인 스레드)"""
        if not hasattr(self, 'prelogin_bar'):
            return
        if not state:
            self.prelogin_bar.hide()
            return
        items = state.get('items', [])

        def short(lst, n=6):
            return ", ".join(lst[:n]) + (f" 외 {len(lst) - n}명" if len(lst) > n else "")

        mode = state.get('mode')
        if mode == 'ask':
            names = [f"{name}({when})" for _, name, when in items]
            tip = "\n".join(f"{name} [{uid}] 업로드 예정 {when}" for uid, name, when in items)
            self.lbl_prelogin_state.setText(
                f"🔑 사전 로그인 대기 {len(items)}명 (24시간 안에 업로드 예정): {short(names)}<br>"
                f"<span style='font-weight:normal; color:#909399;'>버튼을 누르면 한 명씩 크롬을 열어 로그인 상태를 확인합니다 "
                f"(네이버 이상 감지 방지를 위해 아이디 사이 {PRELOGIN_ID_GAP_SEC[0] // 60}~{PRELOGIN_ID_GAP_SEC[1] // 60}분 간격, "
                f"로그인 뒤 1~2분 둘러보고 닫음). 한 번 시작하면 이후 새로 생기는 대상은 자동으로 진행합니다.</span>")
            self.prelogin_progress.hide()
            self.btn_prelogin_start.show()
            self.btn_prelogin_start.setEnabled(True)
            self.btn_prelogin_start.setText(f"▶ 사전 로그인 시작 ({len(items)}명)")
        else:
            results = state.get('results', {})
            total = len(items)
            done = sum(1 for uid, _, _ in items if uid in results)
            labels = {'ok': '✅ 로그인 유지', 'auto': '✅ 자동 로그인', 'captcha': '🔒 캡챠 - 직접 로그인 필요',
                      'fail': '⚠ 로그인 실패 - 직접 로그인 필요', 'error': '⚠ 오류'}
            ok = sum(1 for r in results.values() if r in ('ok', 'auto'))
            capt = sum(1 for r in results.values() if r == 'captcha')
            bad = done - ok - capt
            summary = f"✅ 성공 {ok}" + (f" · 🔒 캡챠 {capt}" if capt else "") + (f" · ⚠ 실패 {bad}" if bad else "")
            tip = "\n".join(f"{name} [{uid}] {when} : {labels.get(results.get(uid), '⏳ 대기')}" for uid, name, when in items)
            self.prelogin_progress.setRange(0, max(total, 1))
            self.prelogin_progress.setValue(done)
            self.prelogin_progress.show()
            self.btn_prelogin_start.hide()
            if mode == 'done':
                need = [name for uid, name, _ in items if results.get(uid) not in ('ok', 'auto')]
                extra = (f"<br><span style='color:#e74c3c;'>직접 로그인 필요: {short(need)}</span>") if need else ""
                self.lbl_prelogin_state.setText(f"🔑 사전 로그인 완료 {done}/{total}명 — {summary}{extra}")
            else:
                cur = state.get('current') or "다음 차례 준비 중"
                self.lbl_prelogin_state.setText(
                    f"🔑 사전 로그인 진행 중 {done}/{total}명 · 남은 {total - done}명 — 지금: <b>{cur}</b><br>"
                    f"<span style='font-weight:normal;'>{summary}</span>")
        self.prelogin_bar.setToolTip(tip)
        self.prelogin_bar.show()

    def on_prelogin_start_clicked(self):
        """'사전 로그인 시작' 버튼: 이번 실행 동안 사전 로그인을 허용하고 스케줄러를 바로 깨움"""
        self.prelogin_approved = True
        self.btn_prelogin_start.setEnabled(False)
        self.btn_prelogin_start.setText("곧 시작합니다...")
        self.log(">>> [사전 로그인] 시작 버튼을 눌러 사전 로그인을 진행합니다.")
        if not self.scheduler_running:
            self.log("    예약 모드가 꺼져 있어 사전 로그인이 진행되지 않습니다. 예약 모드를 켜주세요.")
        self.scheduler_wake.set()

    def keep_sessions_alive(self, tasks):
        """SESSION_KEEPALIVE_HOURS 시간대에 시트의 모든 아이디를 하루 한 번씩 열어 로그인 세션 갱신.
        한 번에 한 아이디만 처리하고 돌아감 (업로드 예약이 생기면 바로 업로드가 먼저 돌 수 있게)"""
        import time
        import random
        from datetime import datetime, timedelta
        now = datetime.now()
        if not (SESSION_KEEPALIVE_HOURS[0] <= now.hour < SESSION_KEEPALIVE_HOURS[1]):
            return
        if not hasattr(self, 'keepalive_done'):
            self.keepalive_done = {} # uid -> 세션 유지를 마친 날짜
        if not hasattr(self, 'prelogin_checked'):
            self.prelogin_checked = {}
        today = now.date()
        if time.time() < getattr(self, 'keepalive_next_at', 0):
            return

        def parse_time(t):
            for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
                try:
                    return datetime.strptime(str(t.get('next_run', '')), fmt)
                except Exception:
                    pass
            return None

        # 업로드 시각이 됐거나 곧(PRELOGIN_SKIP_MIN분 이내) 될 작업이 있으면 세션 유지는 미룸
        times = [rt for rt in (parse_time(t) for t in tasks) if rt]
        if any(rt <= now + timedelta(minutes=PRELOGIN_SKIP_MIN) for rt in times):
            return

        # 아이디별 대표 작업 (진행 중인 작업 우선 -> 캡챠 표시를 그 칸에 할 수 있게)
        by_uid = {}
        for t in tasks:
            uid = t.get('id')
            if not uid or not t.get('pw'):
                continue
            cur = by_uid.get(uid)
            if cur is None or (cur.get('is_completed') and not t.get('is_completed')):
                by_uid[uid] = t
        # [이상 감지 방지] 다른 아이디를 닫은 지 얼마 안 됐으면 다음 루프에서
        if self._switch_wait_left() > 0:
            return
        # 로그인 확인이 가장 오래된 아이디부터 (매일 모든 아이디를 열지 않고 KEEPALIVE_IDLE_DAYS일 넘게 안 쓴 아이디만)
        never = datetime(2000, 1, 1)
        for uid, task in sorted(by_uid.items(), key=lambda x: self._last_session_touch(x[0]) or never):
            if self.keepalive_done.get(uid) == today:
                continue
            touched = self._last_session_touch(uid)
            if touched and now - touched < timedelta(days=KEEPALIVE_IDLE_DAYS):
                self.keepalive_done[uid] = today
                continue
            # 캡챠/로그인 실패로 막혀 있는 아이디는 건드리지 않음 (사람이 직접 로그인해야 함)
            if uid in self.captcha_ids or self._captcha_lock_reason(uid):
                self.keepalive_done[uid] = today
                continue
            # 최근 몇 시간 안에 이미 브라우저를 열어 확인한 아이디(사전 로그인 등)는 건너뜀
            last = self.prelogin_checked.get(uid)
            if last and now - last < timedelta(hours=6):
                self.keepalive_done[uid] = today
                continue
            # 수동 로그인을 기다리며 브라우저가 열려 있는 아이디는 건드리지 않음
            if uid in self.login_watchers:
                continue
            self.keepalive_done[uid] = today
            self.prelogin_checked[uid] = now
            touch_url = None
            try:
                touch_url = self.sheet_mgr.get_cafe_url(task.get('cafe_name', '')) if task.get('cafe_name') else None
            except Exception:
                pass
            when = ""
            rt = parse_time(task)
            if rt and not task.get('is_completed'):
                when = rt.strftime("%m-%d %H:%M")
            self._prelogin_one(uid, task, when, label="세션 유지", touch_url=touch_url, check_only=True, dwell=KEEPALIVE_DWELL_SEC)
            # 세션 유지끼리는 SESSION_KEEPALIVE_GAP_SEC 간격 (사전 로그인 간격보다 짧음 - 아이디/비밀번호는 넣지 않으므로)
            self.keepalive_next_at = time.time() + random.uniform(*SESSION_KEEPALIVE_GAP_SEC)
            self.next_switch_at = self.keepalive_next_at
            return

    def _prelogin_one(self, uid, task, when, label="사전 로그인", touch_url=None, check_only=False, dwell=PRELOGIN_DWELL_SEC):
        """아이디 하나의 브라우저를 열어 로그인 상태 확인 -> 풀려 있으면 자동 로그인(캡챠 기록에 따라 막힐 수 있음),
        실패하면 브라우저를 로그인 화면에 띄워둔 채 알림. touch_url이 있으면 로그인 확인 후 그 페이지(카페)도 잠깐 방문"""
        import time
        import random
        from datetime import datetime, timedelta
        port = get_port_for_id(uid)
        profile_dir = get_profile_dir(uid)
        if label == "사전 로그인":
            self.update_log_signal(f">>> [사전 로그인] {uid} 업로드 예정({when}) 전 로그인 상태 확인 (Port: {port})")
        else:
            self.update_log_signal(f">>> [{label}] {uid} 로그인 상태 확인 (Port: {port})")

        bot = NaverCafeBot()
        keep_open = False
        result = 'error'
        try:
            bot.start_browser(port=port, profile_dir=profile_dir)
            if bot.login(uid, task.get('pw', '')):
                result = 'ok'
                self.update_log_signal(f"    [{label}] {uid} 로그인 유지 중 - 확인 완료")
                self.on_login_confirmed(uid, task)
                self._dwell_after_login(bot, uid, label, touch_url, dwell)
            elif check_only:
                result = 'fail'
                # 새벽 세션 유지에서는 아이디/비밀번호를 넣지 않음 (보호조치 방지) - 업로드 24시간 전 사전 로그인에서 처리
                self.update_log_signal(f"    [{label}] {uid} 로그인이 풀려 있음 - 업로드 24시간 전 사전 로그인에서 처리합니다.")
            elif task.get('pw') and self._auto_login_with_retry(bot, uid, task['pw']):
                result = 'auto'
                self.update_log_signal(f"    [{label}] {uid} 로그인이 풀려 있어 자동 로그인 완료")
                self.on_login_confirmed(uid, task)
                self._dwell_after_login(bot, uid, label, touch_url, dwell)
            else:
                keep_open = True
                try:
                    if "nidlogin" not in bot.driver.current_url and "login" not in bot.driver.current_url:
                        bot.driver.get("https://nid.naver.com/nidlogin.login")
                except:
                    pass
                result = 'captcha' if bot.last_login_error == "captcha" else 'fail'
                if bot.last_login_error == "captcha":
                    title, reason = "캡챠로 수동로그인 필요", "자동 로그인 중 캡챠(자동입력 방지)가 떴습니다."
                    if bot.login_blocked_since:
                        reason = f"{bot.login_blocked_since}에 캡챠가 떠서 자동 로그인을 멈춘 상태입니다."
                    if re.match(r"\d{4}-\d{2}-\d{2}", str(task.get('next_run', ''))):
                        self.set_captcha_flag(task, when)
                    # PRELOGIN_CAPTCHA_RETRY_MIN분 뒤 로그인 상태(쿠키)만 다시 확인 - 자동 로그인 입력은 캡챠 기록에 따라 막힘
                    self.prelogin_checked[uid] = datetime.now() - timedelta(hours=PRELOGIN_RECHECK_HOURS) + timedelta(minutes=PRELOGIN_CAPTCHA_RETRY_MIN)
                    reason += (f"\n보호조치 방지: {self._captcha_lock_reason(uid) or '자동 로그인 일시 중지'}"
                               f"\n(로그인 상태만 {PRELOGIN_CAPTCHA_RETRY_MIN}분마다 확인하고, 아이디/비밀번호는 다시 입력하지 않습니다)")
                else:
                    title, reason = "사전 로그인 필요", "로그인이 풀려 있고 자동 로그인에 실패했습니다 (비밀번호/추가 인증 등)."
                self.update_log_signal(f"    [{label}] {uid} {title} - 열린 브라우저에서 직접 로그인해주세요.")
                # 열어둔 브라우저에서 로그인하면 바로 캡챠 표시를 해제하도록 지켜봄 (다음 재시도까지 기다리지 않게)
                if uid not in self.login_watchers:
                    self.login_watchers.add(uid)
                    threading.Thread(target=self._watch_manual_login, args=(uid, port, profile_dir), daemon=True).start()
                self.alert_signal(
                    f"login:{uid}",
                    title,
                    f"[{uid}] {'업로드 예정: ' + when if when else label} ({task.get('name', '')} / {task.get('cafe_name', '')})\n\n"
                    f"{reason}\n"
                    f"열려 있는 브라우저(Port {port})에서 '로그인 상태 유지'를 체크하고 직접 로그인해주세요."
                )
        except Exception as e:
            result = 'error'
            self.update_log_signal(f"    [{label}] {uid} 확인 중 오류: {e}")
        finally:
            # 실패 시엔 사용자가 로그인할 수 있도록 브라우저를 그대로 둠 (업로드 시 같은 포트로 이어서 사용)
            if not keep_open:
                try:
                    bot.close_browser(wait=0)
                except:
                    pass
            self._note_browser_closed(uid)
        return result

    def _dwell_after_login(self, bot, uid, label, touch_url, dwell):
        """[이상 감지 방지] 로그인 확인 뒤 바로 닫고 다음 아이디로 넘어가지 않도록 네이버/카페를 잠깐 둘러봄.
        카페까지 들어가면 세션도 사용 중인 상태로 갱신됨 (오래 안 쓰면 로그인이 풀리는 것 방지)"""
        import random
        if not dwell:
            return
        sec = random.uniform(*dwell)
        self.update_log_signal(f"    [{label}] {uid} 바로 닫지 않고 {int(sec)}초 동안 네이버/카페를 둘러봅니다 (이상 감지 방지).")
        try:
            bot.browse_like_user(["https://www.naver.com", touch_url], sec)
        except Exception:
            pass

    def _session_touch_path(self):
        return os.path.join(get_data_dir(), "session_touch.json")

    def _load_session_touch(self):
        """아이디별 마지막 로그인 확인 시각 {uid: 'YYYY-MM-DD HH:MM:SS'} (프로그램을 껐다 켜도 유지 -> 켤 때마다 전부 다시 확인하지 않게)"""
        if not hasattr(self, 'session_touch'):
            try:
                with open(self._session_touch_path(), encoding='utf-8') as f:
                    self.session_touch = json.load(f)
            except Exception:
                self.session_touch = {}
        return self.session_touch

    def _last_session_touch(self, uid):
        from datetime import datetime
        try:
            return datetime.strptime(self._load_session_touch().get(uid, ''), "%Y-%m-%d %H:%M:%S")
        except Exception:
            return None

    def _record_session_touch(self, uid):
        from datetime import datetime
        self._load_session_touch()[uid] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        try:
            with open(self._session_touch_path(), 'w', encoding='utf-8') as f:
                json.dump(self.session_touch, f, ensure_ascii=False, indent=2)
        except Exception as e:
            self.update_log_signal(f"    로그인 확인 기록 저장 실패: {e}")

    def _note_browser_closed(self, uid):
        """아이디의 크롬을 닫은 시각 기록 -> 다음 다른 아이디는 PRELOGIN_ID_GAP_SEC 뒤에 열기 (이상 감지 방지)"""
        import time
        import random
        self.last_browser_uid = uid
        self.last_browser_closed_at = time.time()
        self.next_switch_at = time.time() + random.uniform(*PRELOGIN_ID_GAP_SEC)

    def _switch_wait_left(self):
        """사전 로그인/세션 유지에서 다음 아이디를 열 수 있을 때까지 남은 초 (0이면 지금 가능)"""
        import time
        return max(0, getattr(self, 'next_switch_at', 0) - time.time())

    def _wait_before_upload_switch(self, uid):
        """업로드에서 다른 아이디로 바꿀 때 직전 아이디를 닫은 뒤 UPLOAD_ID_GAP_SEC만큼 기다림"""
        import time
        import random
        last_uid = getattr(self, 'last_browser_uid', None)
        if not last_uid or last_uid == uid:
            return
        wait = random.uniform(*UPLOAD_ID_GAP_SEC) - (time.time() - getattr(self, 'last_browser_closed_at', 0))
        if wait <= 0:
            return
        self.update_log_signal(f"    [아이디 전환] {last_uid} → {uid}: 이상 감지 방지를 위해 {int(wait)}초 뒤 크롬을 엽니다.")
        end = time.time() + wait
        while time.time() < end and self.scheduler_running:
            time.sleep(min(5, end - time.time()))

    def _captcha_lock_path(self):
        return os.path.join(get_data_dir(), "captcha_lock.json")

    def _load_captcha_lock(self):
        """캡챠가 뜬 아이디 기록 {uid: {'count': 횟수, 'last': 'YYYY-MM-DD HH:MM:SS'}} (프로그램을 껐다 켜도 유지)"""
        if not hasattr(self, 'captcha_lock'):
            try:
                with open(self._captcha_lock_path(), encoding='utf-8') as f:
                    self.captcha_lock = json.load(f)
            except Exception:
                self.captcha_lock = {}
            # 예전 버전의 캡챠 기록은 오탐이 섞여 있고, 남아 있으면 로그인을 시도하지도 않고 계속 '캡챠'로 실패하므로 지움
            # (비밀번호 오류 기록과 마지막 시도 시각은 유지 -> 보호조치 방지 간격은 그대로)
            old = [uid for uid, info in self.captcha_lock.items() if info.get('count') and info.get('rule') != CAPTCHA_RULE]
            for uid in old:
                for key in ('count', 'last', 'rule'):
                    self.captcha_lock[uid].pop(key, None)
            if old:
                self._save_captcha_lock()
                self.update_log_signal(f"    예전 방식으로 기록된 캡챠 표시 {len(old)}건을 지웠습니다. 다음 로그인 때 다시 확인합니다.")
        return self.captcha_lock

    def _save_captcha_lock(self):
        try:
            with open(self._captcha_lock_path(), 'w', encoding='utf-8') as f:
                json.dump(self.captcha_lock, f, ensure_ascii=False, indent=2)
        except Exception as e:
            self.update_log_signal(f"    캡챠 기록 저장 실패: {e}")

    def _captcha_lock_reason(self, uid):
        """자동 로그인을 막아야 하면 그 이유 문자열, 아니면 None"""
        from datetime import datetime, timedelta
        info = self._load_captcha_lock().get(uid)
        if not info:
            return None
        def parse(key):
            try:
                return datetime.strptime(info.get(key, ''), "%Y-%m-%d %H:%M:%S")
            except Exception:
                return None
        if info.get('bad_pw') and info.get('bad_pw') == self._pw_key(uid):
            return "비밀번호 오류/추가 인증으로 실패한 아이디라 시트 비밀번호가 바뀌거나 수동 로그인할 때까지 자동 로그인 중지"
        if info.get('count', 0) >= CAPTCHA_MAX_AUTO_HITS:
            return f"캡챠가 {info['count']}번 떠서 수동 로그인 전까지 자동 로그인 중지"
        last = parse('last')
        if info.get('count') and last and datetime.now() < last + timedelta(hours=CAPTCHA_COOLDOWN_HOURS):
            return f"캡챠가 떠서 {(last + timedelta(hours=CAPTCHA_COOLDOWN_HOURS)).strftime('%m-%d %H:%M')}까지 자동 로그인 중지"
        last_try = parse('last_try')
        if last_try and datetime.now() < last_try + timedelta(hours=AUTO_LOGIN_MIN_INTERVAL_HOURS):
            return f"최근 자동 로그인({last_try.strftime('%m-%d %H:%M')})한 지 {AUTO_LOGIN_MIN_INTERVAL_HOURS}시간이 안 돼 자동 로그인 보류"
        return None

    def _record_captcha_hit(self, uid):
        from datetime import datetime
        lock = self._load_captcha_lock()
        info = lock.setdefault(uid, {})
        info['count'] = info.get('count', 0) + 1
        info['rule'] = CAPTCHA_RULE
        info['last'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._save_captcha_lock()

    def _pw_key(self, uid, pw=None):
        """시트 비밀번호가 바뀌었는지 비교하기 위한 해시 (비밀번호 자체는 저장하지 않음)"""
        import hashlib
        if pw is None:
            pw = next((t.get('pw') for t in getattr(self, 'tasks', []) or [] if t.get('id') == uid and t.get('pw')), "")
        return hashlib.sha256(f"{uid}:{pw}".encode('utf-8')).hexdigest()[:16]

    def _record_login_try(self, uid, pw, bad_pw=False):
        """자동 로그인(아이디/비밀번호 입력) 시각 기록 + 비밀번호 오류/추가 인증 실패 표시"""
        from datetime import datetime
        lock = self._load_captcha_lock()
        info = lock.setdefault(uid, {})
        info['last_try'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        if bad_pw:
            info['bad_pw'] = self._pw_key(uid, pw)
        self._save_captcha_lock()

    def _clear_captcha_lock(self, uid):
        if self._load_captcha_lock().pop(uid, None) is not None:
            self._save_captcha_lock()

    def _auto_login_with_retry(self, bot, uid, pw):
        """자동 로그인 1회 (보호조치 방지: 캡챠가 뜨면 그 자리에서 다시 입력하지 않고, 이후 일정 시간 자동 로그인을 막음).
        직전 자동 로그인과는 AUTO_LOGIN_GAP_SEC 범위의 랜덤 간격을 둠"""
        import time
        import random
        reason = self._captcha_lock_reason(uid)
        if reason:
            info = self._load_captcha_lock().get(uid, {})
            # 캡챠 기록이 있는 아이디만 '캡챠'로 처리 (나머지는 일반 로그인 실패로 기록)
            bot.last_login_error = "captcha" if info.get('count') else "blocked"
            bot.login_blocked_since = str(info.get('last', ''))[5:16] if info.get('count') else ""
            self.update_log_signal(f"    [자동 로그인] {uid} {reason} (보호조치 방지) - 수동 로그인 필요")
            return False
        gap = random.uniform(*AUTO_LOGIN_GAP_SEC)
        wait = gap - (time.time() - getattr(self, 'last_auto_login_at', 0))
        if wait > 0:
            self.update_log_signal(f"    [자동 로그인] {uid} 연속 로그인 방지를 위해 {int(wait)}초 기다립니다.")
            time.sleep(wait)
        try:
            ok = bot.auto_login(uid, pw)
            self._record_login_try(uid, pw, bad_pw=(not ok and bot.last_login_error == "login_page"))
            if ok:
                self._clear_captcha_lock(uid)
                return True
            if bot.last_login_error == "login_page":
                self.update_log_signal(f"    [자동 로그인] {uid} 비밀번호 오류/추가 인증으로 실패 - 보호조치 방지를 위해 "
                                       "시트 비밀번호가 바뀌거나 수동 로그인할 때까지 다시 입력하지 않습니다.")
            if bot.last_login_error == "captcha":
                self._record_captcha_hit(uid)
                self.update_log_signal(f"    [자동 로그인] {uid} 캡챠가 떠서 다시 입력하지 않습니다. "
                                       f"({self._captcha_lock_reason(uid) or '자동 로그인 일시 중지'})")
            return False
        finally:
            self.last_auto_login_at = time.time()

    def set_captcha_flag(self, task, when):
        """사전 로그인 캡챠: 예약 일정은 그대로 두고 대시보드(빨간 표시)와 시트(일정 칸 메모 + 빨간 글씨)에 표시"""
        from datetime import datetime
        from PySide6.QtCore import QMetaObject, Qt
        uid = task.get('id')
        checked = datetime.now().strftime('%m-%d %H:%M')
        self.captcha_ids[uid] = (checked, task['row_index'], task.get('current_stage_idx'))
        self.sheet_mgr.mark_captcha(
            task['row_index'], uid, task.get('current_stage_idx'),
            f"⚠ [캡챠] 수동로그인 필요\n사전 로그인({checked}) 중 자동입력 방지가 떠서 자동 로그인 불가.\n"
            f"업로드 예정({when}) 전에 '사전 로그인 → 브라우저 열기'로 직접 로그인해주세요."
        )
        QMetaObject.invokeMethod(self, "load_tasks", Qt.QueuedConnection)

    def clear_captcha_flag(self, task):
        """로그인이 확인되면 사전 로그인 캡챠 표시를 해제"""
        # 표시한 칸(같은 아이디의 다른 행일 수 있음)을 지우고, 기록이 없으면(프로그램 재시작 등) 이 작업 칸의 캡챠 메모를 확인해 지움
        flag = self.captcha_ids.pop(task.get('id'), None)
        row_index, stage_idx = (flag[1], flag[2]) if flag else (task['row_index'], task.get('current_stage_idx'))
        if not self.sheet_mgr.clear_captcha_mark(row_index, task.get('id'), stage_idx) and not flag:
            return
        self.update_log_signal(f"    [{task.get('id')}] 로그인이 확인되어 캡챠 표시를 해제했습니다.")
        from PySide6.QtCore import QMetaObject, Qt
        QMetaObject.invokeMethod(self, "load_tasks", Qt.QueuedConnection)

    def restore_captcha_errors(self, uid):
        """로그인이 확인되면 업로드 중 캡챠로 '에러'가 적힌 이 아이디의 일정 칸을 원래 예약 시각으로 되돌림
        (원래 예약을 모르는 예전 에러는 지금 시각으로 -> 다음 예약 루프에서 바로 업로드)"""
        from datetime import datetime
        restored = []
        for t in list(getattr(self, 'tasks', []) or []):
            if t.get('id') != uid or t.get('is_completed') or "캡챠" not in t.get('error', ''):
                continue
            m = re.search(r"원래 예약 (\d{4}-\d{2}-\d{2}(?: \d{2}:\d{2})?)", t['error'])
            new_date = m.group(1) if m else datetime.now().strftime("%Y-%m-%d %H:%M")
            if self.sheet_mgr.restore_schedule_cell(t['row_index'], uid, t.get('current_stage_idx'), new_date):
                t['error'] = ""
                t['next_run'] = new_date
                restored.append(f"{t.get('cafe_name', '')} → {new_date}")
        if restored:
            self.update_log_signal(f"    [{uid}] 로그인이 확인되어 캡챠 에러 일정을 되돌렸습니다: {', '.join(restored)}")
            from PySide6.QtCore import QMetaObject, Qt
            QMetaObject.invokeMethod(self, "load_tasks", Qt.QueuedConnection)

    def on_login_confirmed(self, uid, task=None):
        """로그인 확인 시 사전 로그인 캡챠 표시 해제 + 업로드 캡챠 에러 일정 복구"""
        self._clear_captcha_lock(uid)
        self._record_session_touch(uid)
        if task is None:
            # 완료된 행에는 캡챠 표시가 없으므로 진행 중인 행을 먼저 찾음
            same_id = [t for t in getattr(self, 'tasks', []) or [] if t.get('id') == uid]
            task = next((t for t in same_id if not t.get('is_completed')), same_id[0] if same_id else None)
        if task or uid in self.captcha_ids:
            self.clear_captcha_flag(task or {'id': uid, 'row_index': self.captcha_ids[uid][1],
                                             'current_stage_idx': self.captcha_ids[uid][2]})
        self.restore_captcha_errors(uid)
        # 사전 로그인 안내 줄에서 이 아이디를 '로그인 유지'로 바꿈 (묶음이 이미 끝난 뒤 직접 로그인해도 '직접 로그인 필요'가 남지 않게)
        batch = getattr(self, 'prelogin_batch', None)
        if batch and batch.get('mode') in ('run', 'done') and any(it[0] == uid for it in batch.get('items', [])):
            batch['results'][uid] = 'ok'
            self._emit_prelogin_state()

    def auto_reset_old_completed(self, tasks):
        """N열(남은 업로드)이 0이고 마지막 업로드 후 AUTO_RESET_DAYS일이 지난 작업을 리셋하고 1~4차 일정을 기입"""
        from datetime import datetime, timedelta
        now = datetime.now()

        targets = []
        for task in tasks:
            if not task.get('is_completed'): continue
            if str(task.get('remain_count', '')).strip() != '0': continue

            last_upload = task.get('last_upload', '')
            if not last_upload: continue # 날짜 기록이 없으면 판단 불가 → 건너뜀
            try:
                last_dt = datetime.strptime(last_upload, "%Y-%m-%d %H:%M") if len(last_upload) > 10 else datetime.strptime(last_upload, "%Y-%m-%d")
            except ValueError:
                continue
            if now - last_dt < timedelta(days=AUTO_RESET_DAYS): continue
            targets.append((last_dt, task))

        if not targets:
            return False

        # 날짜별 이미 잡힌 예약 수 (달력에 보이는 전체 예약 기준, 하루 최대 인원 계산용)
        day_counts = count_reservations_by_day(tasks)

        # 오래된 사람부터 빠른 날짜에 배정
        targets.sort(key=lambda x: x[0])
        assigned_times = [] # 이번에 배정한 1차 시각 (서로 겹치지 않게)
        plans = []
        for last_dt, task in targets:
            total = int(task.get('upload_count') or 1)
            make_dates = lambda dt, p=task.get('period', ''), n=total: self.sheet_mgr.build_stage_dates(p, n, dt)
            dates = self._pick_stage_dates(now, assigned_times, day_counts, make_dates)
            plans.append({'row_index': task['row_index'], 'id': task.get('id', ''),
                          'cafe_name': task.get('cafe_name', ''), 'board_name': task.get('board_name', ''),
                          'dates': dates, 'name': task['name'], 'last_upload': task.get('last_upload', '')})

        self.update_log_signal(f">>> 마지막 업로드 후 {AUTO_RESET_DAYS}일 지난 완료 작업 {len(plans)}개 자동 리셋 (하루 최대 {AUTO_RESET_DAILY_MAX}명)")
        results = self.sheet_mgr.bulk_reset_and_schedule(plans)

        reset_any = False
        for plan in plans:
            ok, info = results.get(plan['row_index'], (False, "결과 없음"))
            if ok:
                reset_any = True
                sched = " / ".join(d for d in info if d)
                self.update_log_signal(f"   [{plan['name']}] {plan['cafe_name']} (마지막 {plan['last_upload']}) → {sched}")
            else:
                self.update_log_signal(f"   [{plan['name']}] {plan['cafe_name']} 자동 리셋 건너뜀: {info}")
        return reset_any

    def _pick_stage_dates(self, now, assigned_times, day_counts, make_dates):
        """현재 이후 07:00~23:59 중 랜덤 1차 시각을 골라 1~4차 일정을 만들되,
        모든 단계 날짜의 예약 수가 하루 최대치(AUTO_RESET_DAILY_MAX) 미만인 경우만 채택.
        채택한 일정은 assigned_times / day_counts에 반영하고 일정 목록을 반환"""
        import random
        from datetime import timedelta
        min_gap = timedelta(minutes=AUTO_RESET_MIN_GAP_MIN)
        day = now.replace(hour=0, minute=0, second=0, microsecond=0)

        for _ in range(730): # 최대 2년 뒤까지 탐색
            win_start = max(day.replace(hour=7), now + timedelta(minutes=5))
            win_end = day.replace(hour=23, minute=59)
            if win_start < win_end and day_counts.get(day.strftime("%Y-%m-%d"), 0) < AUTO_RESET_DAILY_MAX:
                for _ in range(20):
                    offset = random.randint(0, int((win_end - win_start).total_seconds() // 60))
                    cand = (win_start + timedelta(minutes=offset)).replace(second=0, microsecond=0)
                    if not all(abs(cand - t) >= min_gap for t in assigned_times):
                        continue
                    dates = make_dates(cand)
                    stage_days = [d[:10] for d in dates if d]
                    # 같은 날 여러 단계가 겹치는 경우까지 고려해 날짜별 추가 건수로 확인
                    if all(day_counts.get(d, 0) + stage_days.count(d) <= AUTO_RESET_DAILY_MAX for d in set(stage_days)):
                        assigned_times.append(cand)
                        for d in stage_days:
                            day_counts[d] = day_counts.get(d, 0) + 1
                        return dates
            # 오늘 시간대가 지났거나 인원이 찼으면 다음 날로
            day += timedelta(days=1)
        raise RuntimeError("배정 가능한 날짜를 찾지 못했습니다.")

    def start_automation(self):
        selected_real_indices = []
        
        # ready 테이블 체크 확인
        for r in range(self.table_ready.rowCount()):
            if self._is_row_checked(self.table_ready, r):
                real_idx = self.table_ready.item(r, 0).data(Qt.UserRole)
                selected_real_indices.append(real_idx)
                
        # scheduled 테이블 체크 확인 (원하면 예약된 것도 강제 실행 가능)
        for r in range(self.table_scheduled.rowCount()):
            if self._is_row_checked(self.table_scheduled, r):
                real_idx = self.table_scheduled.item(r, 0).data(Qt.UserRole)
                selected_real_indices.append(real_idx)
                
        if not selected_real_indices:
            QMessageBox.warning(self, "경고", "선택된 작업이 없습니다.")
            return
        
        # 중복제거 (혹시 모르니)
        selected_real_indices = list(set(selected_real_indices))
        
        # 스레드 실행
        self.worker_thread = threading.Thread(target=self.run_process, args=(selected_real_indices,))
        self.worker_thread.start()

    def show_calendar(self):
        if not hasattr(self, 'tasks') or not self.tasks:
            QMessageBox.information(self, "알림", "작업 목록을 먼저 불러와주세요.")
            return
        dlg = CalendarDialog(self.tasks, self)
        dlg.exec()

    def on_prep_id_changed(self, index):
        if not hasattr(self, 'all_prep_ids') or index < 0:
            return
        uid = self.combo_prep_id.itemData(index)
        if not uid:
            return
            
        port = get_port_for_id(uid)
        self.line_prep_port.setText(str(port))
        
        # UI에 현재 경로 표시
        profile_dir = get_profile_dir(uid)
        if hasattr(self, 'lbl_profile_path'):
            self.lbl_profile_path.setText(f"(캐시: {profile_dir})")
        
    def open_prep_browser(self):
        uid = self.combo_prep_id.currentData()
        port_str = self.line_prep_port.text().strip()
        if not uid or not port_str.isdigit():
            QMessageBox.warning(self, "경고", "아이디를 확인하고 숫자 형태의 포트 번호를 입력하세요.")
            return
            
        port = int(port_str)
        profile_dir = get_profile_dir(uid)
        
        self.log(f">>> 사전 로그인용 브라우저를 엽니다 (ID: {uid}, Port: {port})")
        self.log(f"    브라우저가 열리면 수동으로 [로그인 상태 유지]를 꼭 체크하고 로그인해주세요.")
        self.log(f"    로그인 후 브라우저를 그대로 두셔도 자동 지원되며, 닫아도 세션이 유지됩니다.")
        
        # [수정] 사전로그인 시 수정한 포트번호가 봇 실행 시에도 반영되도록 저장합니다.
        # 다른 아이디가 쓰는 포트면 세션이 꼬이므로 원래 포트로 되돌림
        if not set_port_for_id(uid, port):
            old = get_port_for_id(uid)
            QMessageBox.warning(self, "포트 중복", f"포트 {port}는 다른 아이디가 쓰고 있습니다.\n"
                                f"아이디마다 크롬 로그인 정보가 따로 저장되므로 원래 포트({old})로 엽니다.")
            port = old
            self.line_prep_port.setText(str(port))
        
        # 백그라운드 스레드에서 브라우저 열기 (GUI 멈춤 방지)
        threading.Thread(target=self._run_prep_browser, args=(port, profile_dir, uid)).start()

    def _run_prep_browser(self, port, profile_dir, uid=None):
        try:
            import subprocess
            import os
            
            # 시스템에 설치된 실제 크롬 브라우저 경로 찾기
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
                    
            if not actual_chrome_path:
                self.update_log_signal("수동 브라우저 실행 실패: 시스템에서 크롬을 찾을 수 없습니다.")
                return
                
            # 셀레니움을 완전히 배제하고 순수 크롬을 직접 실행
            cmd = [
                actual_chrome_path,
                f"--remote-debugging-port={port}",
                f"--user-data-dir={profile_dir}",
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-sync",
                "https://nid.naver.com/nidlogin.login"
            ]
            
            subprocess.Popen(cmd)
            self.update_log_signal(">>> [순수 크롬] 브라우저 실행 완료. 로그인 완료 후 창을 닫아주세요.")
            if uid and uid not in self.login_watchers:
                self.login_watchers.add(uid)
                self._watch_manual_login(uid, port, profile_dir)

        except Exception as e:
            self.update_log_signal(f"수동 브라우저 실행 중 에러: {e}")

    def _prefill_login_form(self, bot, uid):
        """수동 로그인 브라우저의 로그인 화면에 시트의 아이디/비밀번호를 미리 입력 (로그인 버튼과 캡챠는 사용자가 직접)"""
        import time
        from selenium.webdriver.common.by import By
        pw = next((t.get('pw') for t in getattr(self, 'tasks', []) or [] if t.get('id') == uid and t.get('pw')), "")
        if not pw:
            self.update_log_signal(f"    [사전 로그인] {uid} 시트에 비밀번호가 없어 직접 입력해야 합니다.")
            return
        try:
            # 이미 열려 있던 브라우저면 로그인 화면이 새 탭으로 열리므로 그 탭을 찾음 (페이지 로딩 대기)
            for _ in range(20):
                login_tab = None
                for handle in bot.driver.window_handles:
                    bot.driver.switch_to.window(handle)
                    if "nidlogin" in bot.driver.current_url:
                        login_tab = handle
                        break
                if login_tab and bot.driver.find_elements(By.ID, "id"):
                    break
                time.sleep(0.5)
            else:
                return # 로그인 화면이 아님 (이미 로그인됨 등)
            bot.fill_login_form(uid, pw)
            self.update_log_signal(f"    [사전 로그인] {uid} 아이디/비밀번호를 입력해두었습니다. 캡챠가 있으면 풀고 로그인 버튼을 눌러주세요.")
        except Exception as e:
            self.update_log_signal(f"    [사전 로그인] {uid} 아이디/비밀번호 자동 입력 실패 (직접 입력해주세요): {e}")

    def _watch_manual_login(self, uid, port, profile_dir, timeout_min=60):
        """수동 로그인 브라우저를 지켜보다가 로그인(NID_SES 쿠키)이 확인되면 캡챠 표시를 해제"""
        import socket
        import time

        def port_open():
            with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
                return sock.connect_ex(('127.0.0.1', int(port))) == 0

        # 크롬이 디버깅 포트를 열 때까지 대기
        for _ in range(30):
            if port_open():
                break
            time.sleep(0.5)
        else:
            self.login_watchers.discard(uid)
            return

        bot = NaverCafeBot()
        try:
            bot.start_browser(port=port, profile_dir=profile_dir)
            self._prefill_login_form(bot, uid)
            deadline = time.time() + timeout_min * 60
            while time.time() < deadline and port_open():
                try:
                    cookies = bot.driver.execute_cdp_cmd("Network.getAllCookies", {}).get('cookies', [])
                except Exception:
                    break # 사용자가 창을 닫음
                if any(c.get('name') == 'NID_SES' for c in cookies):
                    self.update_log_signal(f"    [사전 로그인] {uid} 수동 로그인 확인 완료")
                    # 다음 예약 루프에서 바로 다시 확인하도록 재확인 기록도 지움
                    getattr(self, 'prelogin_checked', {}).pop(uid, None)
                    self.on_login_confirmed(uid)
                    return
                time.sleep(3)
        except Exception as e:
            self.update_log_signal(f"    [사전 로그인] {uid} 로그인 확인 중 오류: {e}")
        finally:
            self.login_watchers.discard(uid)
            # 사용자가 쓰는 브라우저는 닫지 않고 붙어 있던 크롬드라이버만 종료
            try:
                bot.driver.service.stop()
            except Exception:
                pass

    def run_process(self, indices):
        """수동 실행용"""
        if not self.task_run_lock.acquire(blocking=False):
            self.update_log_signal("다른 작업(예약 업로드/사전 로그인)이 진행 중입니다. 끝나면 이어서 실행합니다...")
            self.task_run_lock.acquire()
        try:
            self._run_process_locked(indices)
        finally:
            self.task_run_lock.release()

    def _run_process_locked(self, indices):
        # ID별 포트 할당을 위해 전체 ID 목록 생성
        all_ids = sorted(list(set([t['id'] for t in self.tasks if t['id']])))
        
        current_bot = None
        current_user_id = None
        
        try:
            for idx in indices:
                task = self.tasks[idx]
                uid = task['id']
                
                # 브라우저 전환 필요 여부 확인
                if current_bot is None or current_user_id != uid:
                    if current_bot:
                        current_bot.close_browser()
                        current_bot = None
                    
                    # 새 브라우저 설정
                    port = get_port_for_id(uid)
                        
                    # 공유 폴더 충돌 방지를 위해 로컬 사용자 폴더 내에 크롬 프로필 생성
                    profile_dir = get_profile_dir(uid)
                    
                    self.update_log_signal(f"브라우저 실행 (ID: {uid}, Port: {port})")
                    current_bot = NaverCafeBot()
                    current_bot.start_browser(port=port, profile_dir=profile_dir)
                    current_user_id = uid
                
                
                self.process_single_task(current_bot, task)
                
        except Exception as e:
            error_msg = f"작업 중 오류 발생: {e}"
            try:
                self.handle_task_error(task, error_msg)
            except:
                self.update_log_signal(error_msg)
                
        if current_bot:
            try:
                current_bot.close_browser()
            except:
                pass
                
        self.update_log_signal("모든 작업이 완료되었습니다.")
        # 작업 완료 후 자동 새로고침
        # 메인 스레드에서 실행되어야 함 -> Signal 이용하거나, load_tasks 내부에서 invokeMethod 등 처리 필요
        # 하지만 간단하게 메인 스레드가 아니면 invokeMethod 사용
        # 여기서는 self.load_tasks()가 메인 스레드 UI 접근이 포함되어 있으므로 주의.
        # QMetaObject.invokeMethod를 사용하여 메인 스레드에서 실행되도록 함.
        from PySide6.QtCore import QMetaObject, Qt, Q_ARG
        QMetaObject.invokeMethod(self, "load_tasks", Qt.QueuedConnection)
        
    def handle_task_error(self, task, msg, immediate=False):
        """immediate=True면 재시도 없이 바로 일정 칸에 에러 기록 (캡챠처럼 재시도해도 안 풀리는 경우)"""
        self.update_log_signal(msg)
        
        # 실패 횟수 추적 로직 추가
        if not hasattr(self, 'task_retry_counts'):
            self.task_retry_counts = {}
            
        task_id_key = f"{task.get('id', '')}_{task.get('row_index', '')}"
        current_retries = self.task_retry_counts.get(task_id_key, 0)

        # 그 사이 다른 실행(다른 PC/수동 실행)이 이 단계를 이미 업로드했다면 '완료' 칸을 에러로 덮어쓰지 않음
        stage_idx = task.get('current_stage_idx')
        if stage_idx is not None and self.sheet_mgr.is_stage_completed(task['row_index'], task.get('id'), stage_idx):
            self.update_log_signal(f"[{task['name']}] 이 단계는 이미 업로드 완료로 기록되어 있어 에러를 기록하지 않습니다.")
            self.task_retry_counts[task_id_key] = 0
            return

        # 작업로그 시트에도 실패 기록 (URL 칸에 실패 이유, 날짜 칸에 업로드 시도 시각)
        try:
            fail_reason = " ".join(msg.split("Stacktrace")[0].replace("작업 실패:", "").split())[:200]
            if "등급 부족" in fail_reason:
                # 예) 실패 (등업 필요): 중급 발품사전 등급이 되시면 읽기가 가능한 게시판 입니다. (현재 등급: 새싹 발품)
                log_text = "실패 (등업 필요): " + fail_reason.replace("등급 부족:", "", 1).strip()
            else:
                attempt = "" if immediate else f"({current_retries + 1}/3회) "
                log_text = f"실패{attempt and ' ' + attempt.strip()}: {fail_reason}"
            self.sheet_mgr.log_result(task, log_text, when=task.get('attempt_time'))
        except Exception as log_err:
            print(f"작업로그 실패 기록 에러: {log_err}")

        if immediate or current_retries >= 2:
            self.update_log_signal(f"[{task['name']}] 2회 이상 실패하여 해당 일정 칸에 에러 사유를 기록합니다.")
            
            # J:M 일정 칸에 에러 사유를 잘리지 않게 쓰기 (셀레니움 예외의 Stacktrace만 떼어내고, 발생 시각 포함)
            from datetime import datetime
            reason = msg.split("Stacktrace")[0]
            reason = " ".join(reason.replace("작업 실패:", "").split())
            if len(reason) > 200:
                reason = reason[:200] + "..."
            error_label = f"에러({datetime.now().strftime('%m-%d %H:%M')}): {reason}"

            task['next_run'] = error_label
            self.sheet_mgr.update_date_manual(task['row_index'], error_label, task.get('id'), stage_index=task.get('current_stage_idx'), task_data=task)
            self.task_retry_counts[task_id_key] = 0 # 리셋
            getattr(self, 'task_retry_after', {}).pop(task_id_key, None)
        else:
            self.task_retry_counts[task_id_key] = current_retries + 1
            # 바로(1분 뒤) 다시 하면 같은 이유로 또 실패하는 경우가 많아, 시간을 두고 재시도
            from datetime import datetime, timedelta
            delay = UPLOAD_RETRY_DELAY_MIN[min(current_retries, len(UPLOAD_RETRY_DELAY_MIN) - 1)]
            if not hasattr(self, 'task_retry_after'):
                self.task_retry_after = {}
            retry_at = datetime.now() + timedelta(minutes=delay)
            self.task_retry_after[task_id_key] = retry_at
            self.update_log_signal(f"[{task['name']}] 예약 일정은 유지됩니다. ({self.task_retry_counts[task_id_key]}/2회 재시도 실패)")
            self.update_log_signal(f"  -> 일시적 오류일 수 있어 {delay}분 뒤({retry_at.strftime('%H:%M')}) 다시 시도합니다.")

    def process_single_task(self, bot, task):
        """단일 작업 수행 로직"""
        # task는 딕셔너리
        self.update_log_signal(f"=== 작업 시작: {task['cafe_name']} - {task['board_name']} ===")
        from datetime import datetime
        task['attempt_time'] = datetime.now() # 작업로그 시트에 실패 기록할 때 '업로드 시도 시각'으로 사용

        # 화면/예약 목록을 불러온 뒤 다른 실행이 이미 이 단계를 올렸다면 중복 업로드(및 기존 글 삭제)하지 않음
        stage_idx = task.get('current_stage_idx')
        if stage_idx is not None and self.sheet_mgr.is_stage_completed(task['row_index'], task.get('id'), stage_idx):
            self.update_log_signal(f"[{task['name']}] 이 단계는 이미 업로드 완료로 기록되어 있어 건너뜁니다.")
            return

        # 1. 로그인
        if not bot.login(task['id'], task['pw']):
             # 사전 로그인이 풀려 있으면 그 자리에서 사전 로그인(자동 로그인 + 저장)을 다시 하고 바로 업로드 진행
             self.update_log_signal(f"[{task['name']}] 로그인이 풀려 있어 사전 로그인을 다시 시도합니다.")
             if not (task.get('pw') and self._auto_login_with_retry(bot, task['id'], task['pw'])):
                 if bot.last_login_error == "captcha":
                     # 잠시 뒤 다시 시도해도 캡챠면 바로 시트에 기록하고 알림
                     self.alert_signal(
                         f"login:{task['id']}",
                         "캡챠로 수동로그인 필요",
                         f"[{task['id']}] {task['name']} / {task['cafe_name']}\n\n"
                         f"자동 로그인 중 캡챠(자동입력 방지)가 떠서 업로드하지 못했습니다.\n"
                         f"'사전 로그인 → 브라우저 열기'로 직접 로그인('로그인 상태 유지' 체크)한 뒤 다시 실행해주세요."
                     )
                     # 수동 로그인하면 이 예약 시각으로 일정 칸을 되돌릴 수 있게 원래 예약을 같이 적어둠
                     orig = task.get('next_run', '')
                     base = CAPTCHA_ERROR_MSG
                     if bot.login_blocked_since:
                         # 이번에 캡챠가 뜬 게 아니라, 전에 떠서 자동 로그인을 멈춘 상태
                         base = f"[캡챠] {bot.login_blocked_since}에 뜬 캡챠 때문에 자동 로그인 중지 중 - 브라우저에서 수동로그인 필요"
                     msg = f"{base} (원래 예약 {orig})" if re.match(r"\d{4}-\d{2}-\d{2}", str(orig)) else base
                     self.handle_task_error(task, msg, immediate=True)
                 else:
                     self.handle_task_error(task, "작업 실패: 로그인 불가. 계정 정보나 보안 입력을 확인하세요.")
                 return
             self.update_log_signal(f"[{task['name']}] 사전 로그인 완료 - 지금 바로 업로드를 진행합니다.")
        self.on_login_confirmed(task['id'], task)

        # 2. URL 및 접속
        cafe_url = self.sheet_mgr.get_cafe_url(task['cafe_name'])
        if not cafe_url:
            self.handle_task_error(task, f"작업 실패: '{task['cafe_name']}'의 URL을 찾지 못했습니다. 카페 정보를 확인하세요.")
            return
            
        if not bot.navigate_to_cafe(cafe_url):
             self.handle_task_error(task, f"작업 실패: '{task['cafe_name']}' 카페 접속 실패. 주소나 상태를 확인하세요.")
             return

        # 카페에 가입되어 있지 않으면 '내가 쓴 게시글' 메뉴도 글쓰기 버튼도 없으므로, 삭제/업로드를 시도하지 않고 바로 이유를 알림
        # (예전엔 '메뉴를 찾지 못함' 팝업 뒤 '글쓰기 버튼이 없음'으로 3번 실패해서 진짜 이유를 알 수 없었음)
        problem = bot.cafe_access_problem()
        if problem:
            reason = bot.CAFE_ACCESS_TEXT[problem]
            bot._write_fail(reason) # 화면 캡처 저장
            if problem != "logged_out":
                waiting = problem == "waiting"
                why = "카페 가입 승인을 기다리는 중이라" if waiting else "카페에 가입되어 있지 않아"
                todo = "카페 가입이 승인됐는지 확인" if waiting else f"이 아이디로 '{task['cafe_name']}' 카페에 가입"
                self.alert_signal(
                    f"join:{task.get('id')}:{task.get('cafe_name')}",
                    "카페 가입 승인 대기 중" if waiting else "카페 가입 필요",
                    f"[{task.get('id')}] {task['name']} / {task['cafe_name']}\n\n"
                    f"이 아이디는 {why} 글을 올리지 못했습니다.\n\n"
                    f"1. {todo}\n2. 대기중 표의 '다음예약' 칸을 더블클릭해 시간을 다시 잡기"
                )
            self.handle_task_error(task, f"작업 실패: {reason}", immediate=(problem != "logged_out"))
            return

        # 1-1. 기존 글 삭제 로직 (2주차 이상인 경우)
        # 카페 접속 후에 실행해야 '내가 쓴 게시글' 메뉴가 보임
        # Total Count 계산
        p_str = task.get('period', '')
        if "," in p_str:
            total_cnt = len(p_str.split(','))
        elif p_str:
            total_cnt = 1
        else:
            total_cnt = 1
            
        # [수정] 스케줄러가 지정한 stage_name이 있으면 그것을 우선 사용
        # (만약 4주차 예약이면, 2주차가 안끝났어도 4주차 내용을 가져와야 함)
        if 'stage_name' in task and task['stage_name']:
            stage_name = task['stage_name']
            # stage index도 task에서 가져옴 (없으면 계산)
            current_idx = task.get('current_stage_idx', -1)
            is_first_stage = (current_idx == 0)
        else:
            # 기존 로직 (수동 실행 등)
            stage_name = self.sheet_mgr.get_current_period_name(p_str, task.get('remain_count', task.get('upload_count')), str(total_cnt))
            current_idx = -1 # 알수없음
            is_first_stage = False # 보수적 접근
            
        # [수정] 첫 번째 단계(인덱스 0)이거나, 이름에 '2주'가 포함된 경우 기존 글 삭제
        # 사용자의 요청: "꼭 2주 시작이 아니라도 맨 처음 게시글을 쓸때는 지우는 기능"
        if current_idx != -1:
             is_first_stage = (current_idx == 0)
        
        if (stage_name and "2주" in stage_name) or is_first_stage:
            self.update_log_signal(f"[{task['name']}] 첫 게시글({stage_name}) 또는 2주차 작업 감지: 기존 게시글 전체 삭제를 시도합니다.")
            known_urls = self.sheet_mgr.get_logged_urls(task.get('id'), task.get('cafe_name'))
            if bot.delete_all_my_posts(cafe_url, known_urls):
                self.update_log_signal(f">>> 기존 게시글 삭제 확인 완료 (지운 글 {bot.last_delete_count}개).")
            else:
                # 새 글은 예정대로 올리되, 예전 글이 남았다는 것을 반드시 알림 (예전엔 조용히 넘어가서 몰랐음)
                self.update_log_signal(f">>> [주의] 기존 게시글 삭제 실패: {bot.last_delete_error} - 새 글은 그대로 올립니다.")
                self.alert_signal(
                    f"delete:{task.get('id')}:{task.get('cafe_name')}",
                    "기존 글 삭제 실패",
                    f"[{task.get('id')}] {task['name']} / {task['cafe_name']}\n\n"
                    f"새 글을 올리기 전에 예전 글을 지우지 못했습니다.\n사유: {bot.last_delete_error}\n\n"
                    f"새 글은 예정대로 올립니다. 카페의 '내가 쓴 게시글'에서 예전 글을 직접 지워주세요."
                )
            # 삭제 후 다시 카페 메인으로 돌아와야 글쓰기 진입 가능
            bot.navigate_to_cafe(cafe_url)

        if not bot.enter_board(task['board_name']):
             self.handle_task_error(task, f"작업 실패: 게시판 '{task['board_name']}' 진입 실패. 카페에 해당 게시판이 있는지 확인하세요.")
             return
        
        # 3. 컨텐츠 로드
        # total_cnt already calculated above
        
        # [수정] stage 인덱스 확정
        if 'current_stage_idx' in task:
             stage = task['current_stage_idx'] + 1 # 1-based for get_body_for_stage
        else:
             stage = self.sheet_mgr.get_stage_index(p_str, task.get('remain_count', task.get('upload_count')), str(total_cnt))
        
        # stage_name은 위에서 이미 결정됨
        
        self.update_log_signal(f"[{task['name']}] 단계: {stage} ({stage_name})")
        
        # [DEBUG] 인덱스 확인
        self.update_log_signal(f"[DEBUG] Stage Index: {stage} (Logic: {task.get('current_stage_idx', -99)} + 1)")

        # 본문 텍스트 (제목/내용)
        # 1. 컬럼에서 본문 가져오기 (우선순위)
        stage_body = self.sheet_mgr.get_body_for_stage(task, stage)
        if stage_body:
            task['body'] = stage_body
            
        # 2. 폴더에서 가져오기 (보조/없을 경우, 또는 고급 포맷)
        folder_title, folder_data, is_advanced = bot.load_text_from_folder(task['file_path'], stage=stage, stage_name=stage_name)
        
        if is_advanced:
            # 고급 포맷이면 folder_data가 content_list (list of dict)
            post_content = folder_data
            
            # 여기서 제목 결정 (폴더 제목 우선, 없으면 시트 제목)
            final_title = folder_title if folder_title else task['title']
            
            # 만약 시트 본문(J열 등)이 있다면? -> 맨 뒤에 추가?
            # 사용자 의도는 텍스트 파일이 메인.
            # 하지만 J열에 뭔가를 적었다면 무시하기 아까우니 맨 뒤에 추가해줌.
            if stage_body:
                 post_content.append({'type': 'text', 'value': stage_body})
                 
        else:
            # 기존 로직 (folder_data is body string)
            folder_body = folder_data
            final_title = folder_title if folder_title else task.get('title', "(제목없음)")
            
            # 폴더 본문이 있고, 컬럼 본문이 없으면 폴더 본문 사용
            if folder_body and not stage_body:
                task['body'] = folder_body
            
            # 전문구/후문구
            before_txt = bot.load_simple_text(task['file_path'], "전문구", stage=stage, stage_name=stage_name)
            after_txt = bot.load_simple_text(task['file_path'], "후문구", stage=stage, stage_name=stage_name)
            
            # 4. 컨텐츠 구성 (Legacy)
            content_order = self.get_content_order_for_task_idx(task['row_index'])
            post_content = []
            
            # 이미지 찾기
            before_imgs = bot.find_images(task['file_path'], "전", stage=stage, stage_name=stage_name)
            after_imgs = bot.find_images(task['file_path'], "후", stage=stage, stage_name=stage_name)

            for item in content_order:
                if item == "before_img":
                    for img in before_imgs: post_content.append({'type': 'image', 'value': img})
                elif item == "after_img":
                    for img in after_imgs: post_content.append({'type': 'image', 'value': img})
                elif item == "before_txt":
                    val = before_txt if before_txt else task.get('before_txt', '')
                    if val: post_content.append({'type': 'text', 'value': val})
                elif item == "after_txt":
                    val = after_txt if after_txt else task.get('after_txt', '')
                    if val: post_content.append({'type': 'text', 'value': val})
                elif item == "body":
                    if task['body']: 
                        # [수정] 본문 시작 전에 명시적 줄바꿈(빈 줄) 추가
                        # 이전 요소(이미지나 텍스트)와 본문 사이에 공백 라인을 두기 위함
                        post_content.append({'type': 'text', 'value': '\n'})
                        post_content.append({'type': 'text', 'value': task['body']})
                
        # 5. 글쓰기
        result_url = bot.write_post(final_title, post_content)
        
        if result_url:
             self.update_log_signal(f"성공: {result_url}")
             if hasattr(self, 'task_retry_counts'):
                 self.task_retry_counts.pop(f"{task.get('id', '')}_{task.get('row_index', '')}", None)
             if hasattr(self, 'task_retry_after'):
                 self.task_retry_after.pop(f"{task.get('id', '')}_{task.get('row_index', '')}", None)

             # 카운트 감소 및 상태 업데이트 (먼저 수행해야 로그에 반영됨)
             # 카운트 감소 및 상태 업데이트 (먼저 수행해야 로그에 반영됨)
             # [수정] stage_index 전달
             stage_idx = task.get('current_stage_idx')
             success, new_count_str = self.sheet_mgr.decrement_upload_count(task['row_index'], task['upload_count'], task.get('id'), stage_index=stage_idx)
             
             if success and new_count_str:
                 # 메모리 상의 task 정보 업데이트 (로그 기록용)
                 task['upload_count'] = new_count_str
             
             # 로그 기록 (업데이트된 상태로 기록)
             self.sheet_mgr.log_result(task, result_url)
             
             # 다음 예약 설정 (업데이트된 카운트 기반)
             try:
                 # 만약 완료되었다면('완료'), update_next_run은 동작하지 않아야 함 (이미 빈칸처리됨 decrement에서?)
                 # decrement는 NEXT_RUN을 건드리지 않음. reset_task가 건드림.
                 # update_next_run은 "다음 예정일"을 계산함.
                 # 완료 상태가 아니라면 계산.
                 if new_count_str != "완료":
                     self.sheet_mgr.update_next_run(task['row_index'], task['period'], new_count_str, task.get('id'))
                 else:
                     # 완료되면 Next Run 지우기 (이미 지워져 있을 수 있지만 확실히)
                     self.sheet_mgr.update_date_manual(task['row_index'], "", task.get('id'))
             except:
                 pass
        else:
             reason = getattr(bot, 'last_write_error', '') or "요소 찾기, 시간 초과 등"
             if getattr(bot, 'last_write_error_permanent', False):
                 # 등급 부족처럼 재시도해도 안 풀리는 경우: 네이버 안내 문구 그대로 바로 에러 기록
                 self.handle_task_error(task, f"작업 실패: {reason}", immediate=True)
             else:
                 self.handle_task_error(task, f"작업 실패: 글쓰기 오류 ({reason})")

    def get_content_order_for_task_idx(self, task_idx):
        # 사용자 요청: 전, 후, 본문 순서 (이미지 -> 텍스트)
        # 전 사진 -> 후 사진 -> 본문 
        return ["before_img", "after_img", "body"]

class EmittingStream(QObject):
    textWritten = Signal(str)

    def write(self, text):
        self.textWritten.emit(str(text))
        
    def flush(self):
        pass

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainApp()
    
    # stdout 리다이렉션 설정
    # WorkerSignals는 쓰레드용, 메인에서도 쓸 수 있게
    # 여기서는 간단히 window.log에 직접 연결하거나 시그널 사용
    
    sys.stdout = EmittingStream()
    sys.stdout.textWritten.connect(window.log)
    sys.stderr = EmittingStream()
    sys.stderr.textWritten.connect(window.log)

    signals = WorkerSignals()
    signals.log.connect(window.log)
    window.update_log_signal = signals.log.emit
    signals.alert.connect(window.show_alert)
    window.alert_signal = signals.alert.emit
    signals.prelogin.connect(window.on_prelogin_state)
    window.prelogin_state_signal = signals.prelogin.emit
    
    window.show()
    sys.exit(app.exec())