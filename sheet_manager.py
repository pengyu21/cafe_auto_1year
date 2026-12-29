import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime, timedelta
import random
import glob
import os
import sys

# Constants removed, will be instance variables

SHEET_URL = "https://docs.google.com/spreadsheets/d/1LNB7mhszGpWRPrIIh7YZz0Rcdmx9EgFp7SRRFB2A87o/edit?gid=1044519412#gid=1044519412"

def get_resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    import sys
    import os
    
    paths_to_check = []
    
    # 1. Directory of the executable or script
    if getattr(sys, 'frozen', False):
        exe_dir = os.path.dirname(sys.executable)
        paths_to_check.append(exe_dir)
        paths_to_check.append(os.path.dirname(exe_dir)) # In case exe is in dist/
    else:
        exe_dir = os.path.dirname(os.path.abspath(__file__))
        paths_to_check.append(exe_dir)
        
    # 2. Current working directory
    paths_to_check.append(os.path.abspath("."))
    
    # Search all locations
    for base_dir in paths_to_check:
        full_path = os.path.join(base_dir, relative_path)
        if os.path.exists(full_path):
            return full_path
            
    # 3. Fallback to PyInstaller temp folder
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

class GoogleSheetManager:
    def __init__(self, key_file="service_account.json"):
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ]
        
        # Constants removed, will be instance variables
        key_path = get_resource_path(key_file)
        
        creds = Credentials.from_service_account_file(key_path, scopes=scopes)
        self.client = gspread.authorize(creds)
        self.doc = self.client.open_by_url(SHEET_URL)
        self.task_sheet = self.doc.worksheet("카페작업리스트")
        self.board_sheet = self.doc.worksheet("게시판")

        # Constants removed, will be instance variables
        self.COL_NO = 0
        self.COL_NAME = 1
        self.COL_ID = 2
        self.COL_PW = 3
        self.COL_CAFE_NAME = 4
        self.COL_BOARD_NAME = 5
        self.COL_PRESET = 6
        self.COL_PRESET = 6
        self.COL_UPLOAD_CNT = 7
        self.COL_REMAIN_CNT = 5 # F (Default) -> 13 (N)
        self.COL_REMAIN_CNT = 13 # [수정] N열 (Index 13)
        self.COL_BODY_1 = 8  # 1차 (J -> index 9? No 0-based. H=7, I=8??)
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        self.COL_FILE_PATH = 8 # I
        self.COL_BODY_1 = 9    # J
        self.COL_BODY_2 = 10   # K
        self.COL_BODY_3 = 11   # L
        self.COL_BODY_4 = 12   # M
        self.COL_TITLE = 13    # N (Title? or I=8?)
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        self.COL_FILE_PATH = 8 
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        self.COL_PORT = 14     # O
        self.COL_URL = 15      # P
        self.COL_NEXT_RUN = 16 # Q
        self.COL_UPLOAD_TIME = 17 # R
        
        # Constants removed, will be instance variables
        self._map_columns()

        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        if not hasattr(self, 'COL_SCHED_1'): self.COL_SCHED_1 = 9
        
        # Constants removed, will be instance variables
        self.PERIOD_MAP = {
            "1주": 7,
            "2주": 14,
            "3주": 21,
            "4주": 28,
            "5주": 35,
            "6주": 42,
            "1달": 30,
            "한달": 30,
            "1개월": 30,
            "3달": 90,
            "꽭달": 90,
            "3개월": 90,
            "4달": 120,
            "꽕달": 120,
            "4개월": 120,
            "5달": 150,
            "떎꽢달": 150,
            "5개월": 150,
            "60일": 60,
            "2달": 60,
            "몢달": 60,
            "2개월": 60,
            "8주": 56,
            "6달": 180,
            "뿬꽢달": 180,
            "6개월": 180,
            "1년": 365
        }
        if not hasattr(self, 'COL_SCHED_2'): self.COL_SCHED_2 = 10
        if not hasattr(self, 'COL_SCHED_3'): self.COL_SCHED_3 = 11
        if not hasattr(self, 'COL_SCHED_4'): self.COL_SCHED_4 = 12

        # Constants removed, will be instance variables
        try:
            self.log_sheet = self.doc.worksheet("작업로그")
        except:
            try:
                self.log_sheet = self.doc.add_worksheet(title="작업로그", rows=1000, cols=10)
                self.log_sheet.append_row(["No", "이름", "아이디", "카페명", "게시판紐", "남은 업로드 닔", "URL", "업로드 궇吏"])
            except:
                print("작업로그 시트 생성 실패")

        # Constants removed, will be instance variables
        self.load_presets()

    def _map_columns(self, all_rows=None):
        """헤더를 읽어 컬럼 인덱스를 동적으로 매핑 (상위 5행 검색)"""
        try:
            # Constants removed, will be instance variables
            if all_rows is None:
                all_rows = self.task_sheet.get_all_values()
            if not all_rows:
                print("DEBUG: Sheet is completely empty.")
                return

            headers = []
            header_row_idx = 0
            
            # Constants removed, will be instance variables
            mapping = {
                'COL_NO': ['No', '번호'],
                'COL_NAME': ['이름', 'Name'],
                'COL_ID': ['아이디', 'ID'],
                'COL_PW': ['비번', '鍮꾨번호', 'Pass'],
                'COL_CAFE_NAME': ['카페명', 'Cafe'],
                'COL_BOARD_NAME': ['게시판', 'Board'],
                'COL_PRESET': ['단계', 'Preset', 'Period', '업로드'], # '업로드' included here (Period)
                'COL_UPLOAD_CNT': ['업로드 닔', 'Count', '횟수'], # '업로드' removed (ambiguous)

                'COL_FILE_PATH': ['파일', 'Path', '위치'],
                'COL_BODY_1': ['1차', 'Body1', 'J열'],
                'COL_BODY_2': ['2차', 'Body2', 'K열'],
                'COL_BODY_3': ['3차', 'Body3', 'L열'],
                'COL_BODY_4': ['4차', 'Body4', 'M열'],
                'COL_TITLE': ['제목', 'Title'],
                'COL_TITLE': ['제목', 'Title'],
                'COL_REMAIN_CNT': ['남은', 'Remain'], # 'Count' removed to avoid conflict with Upload Count
                'COL_URL': ['URL', '링크', '주소'],
                'COL_NEXT_RUN': ['다음예약', 'Next Run', '예약일'],
                'COL_PORT': ['포트', 'Port']
            }

            # Constants removed, will be instance variables
            best_score = 0
            best_row = None
            
            for r_idx in range(min(5, len(all_rows))):
                row = all_rows[r_idx]
                score = 0
                for kw_list in mapping.values():
                    for cell in row:
                        if any(k in str(cell) for k in kw_list):
                            score += 1
                            break
                
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                if score >= 3 and score > best_score:
                    best_score = score
                    best_row = row
                    header_row_idx = r_idx
            
            if best_row:
                headers = best_row
                print(f"DEBUG: Found Header at Row {header_row_idx+1}: {headers}")
                self.HEADER_ROW_INDEX = header_row_idx
            else:
                print("DEBUG: Could not find a valid header row. Using default (Row 1).")
                headers = all_rows[0]
                self.HEADER_ROW_INDEX = 0

            # Constants removed, will be instance variables
            for attr_name, keywords in mapping.items():
                found = False
                for idx, h_text in enumerate(headers):
                    cell_val = str(h_text)
                    
                    # Constants removed, will be instance variables
                    if attr_name == 'COL_UPLOAD_CNT':
                        if any(x in cell_val for x in ['궇吏', 'Date', 'Time']):
                            continue

                    for kw in keywords:
                        if kw in cell_val:
                            setattr(self, attr_name, idx)
                            found = True
                            break
                    if found: break
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            if self.COL_NEXT_RUN != 9:
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                pass
        except Exception as e:
            print(f"Map Columns Error: {e}")

    def _load_log_counts(self):
        """작업로그 시트에서 각 이름별 작업 횟수 카운트"""
        log_counts = {}
        try:
            # Constants removed, will be instance variables
            names = self.log_sheet.col_values(2)
            # Constants removed, will be instance variables
            if len(names) > 1:
                for name in names[1:]:
                    if name:
                        log_counts[name] = log_counts.get(name, 0) + 1
        except Exception as e:
            print(f"Log Count Load Error: {e}")
        return log_counts

    def load_presets(self):
        import json
        try:
            preset_path = get_resource_path('presets.json')
            with open(preset_path, 'r', encoding='utf-8') as f:
                self.presets = json.load(f)
        except:
            self.presets = {}

    def get_cafe_url(self, cafe_name):
        """Looks up the cafe URL from the '게시판' sheet."""
        try:
            # Constants removed, will be instance variables
            cell = self.board_sheet.find(cafe_name, in_column=2)
            if cell:
                return self.board_sheet.cell(cell.row, 1).value
        except Exception as e:
            print(f"Error finding cafe URL for {cafe_name}: {e}")
        return None

    def _parse_date_robust(self, date_str):
        """다양한 포맷의 날짜 문자열을 파싱하여 정규화된 문자열(YYYY-MM-DD HH:MM 또는 YYYY-MM-DD)로 반환"""
        if not date_str: return ""
        date_str = str(date_str).strip()
        if not date_str: return ""

        formats = [
            "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
            "%Y.%m.%d %H:%M:%S", "%Y.%m.%d %H:%M", "%Y.%m.%d",
            "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M", "%Y/%m/%d"
        ]
        
        for fmt in formats:
            try:
                dt = datetime.strptime(date_str, fmt)
                if "H" in fmt: return dt.strftime("%Y-%m-%d %H:%M")
                else: return dt.strftime("%Y-%m-%d")
            except ValueError: continue
            
        try:
             norm_str = date_str.replace('.', '-').replace('/', '-')
             parts = norm_str.split('-')
             if len(parts) == 2:
                 now = datetime.now()
                 dt = datetime.strptime(f"{now.year}-{norm_str}", "%Y-%m-%d")
                 return dt.strftime("%Y-%m-%d")
        except: pass
        return ""

    def _summarize_errors(self, data_rows, data_start_row):
        """일정 칸(J~M)에 '에러'가 기록된 건수와 목록 집계 (업로드 2회 실패 시 handle_task_error가 기록)
        반환: {'counts': [1차, 2차, 3차, 4차 건수], 'items': [(단계, 행번호, 이름, 카페명, 게시판, 에러내용)]}"""
        sched_cols = [self.COL_SCHED_1, self.COL_SCHED_2, self.COL_SCHED_3, self.COL_SCHED_4]
        counts = [0] * len(sched_cols)
        items = []
        for offset, row in enumerate(data_rows):
            for stage, col in enumerate(sched_cols):
                val = str(row[col]).strip() if col < len(row) else ""
                if "에러" in val:
                    counts[stage] += 1
                    items.append((stage + 1, data_start_row + offset + 1, row[self.COL_NAME],
                                  row[self.COL_CAFE_NAME], row[self.COL_BOARD_NAME], val.replace("\n", " ")))
        return {'counts': counts, 'items': items}

    def _get_verified_row_index(self, row_index, task_id):
        """주어진 row_index의 ID가 task_id와 일치하는지 확인하고, 다르면 다시 검색하여 올바른 행을 반환"""
        if not task_id:
            return row_index
            
        try:
            # Constants removed, will be instance variables
            try:
                current_id_val = self.task_sheet.cell(row_index, self.COL_ID + 1).value
            except:
                current_id_val = None
            
            # Constants removed, will be instance variables
            if current_id_val == task_id:
                return row_index
                
            # Constants removed, will be instance variables
            print(f"DEBUG: Row mismatch! Expected {task_id}, found {current_id_val}. Searching for correct row...")
            id_list = self.task_sheet.col_values(self.COL_ID + 1)
            for i, val in enumerate(id_list):
                if val == task_id:
                    found_idx = i + 1
                    print(f"DEBUG: Found correct row at {found_idx}")
                    return found_idx
                    
            print(f"CRITICAL: Could not find task ID {task_id} in sheet.")
            return None # 찾지 못함
            
        except Exception as e:
            print(f"Error verifying row index: {e}")
            return row_index # 에러 발생 시 원래 인덱스 반환 (혹은 None?) -> 안전하게 원래값
    def get_tasks(self):
        """Reads all tasks from '카페작업리스트'."""
        try:
            rows = self.task_sheet.get_all_values()

            # Constants removed, will be instance variables
            if not hasattr(self, 'HEADER_ROW_INDEX') or self.HEADER_ROW_INDEX is None:
                self._map_columns(all_rows=rows)
        except Exception as e:
            print(f"Error fetching sheet data or mapping columns: {e}")
            return []

        tasks = []
        
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        start_row_idx = getattr(self, 'HEADER_ROW_INDEX', 0)
        
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        
        # Constants removed, will be instance variables
        data_start_row = start_row_idx + 1
        if data_start_row >= len(rows):
             return tasks # No data rows

        self.error_summary = self._summarize_errors(rows[data_start_row:], data_start_row)

        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        
        # Constants removed, will be instance variables
        dir_cache = {}

        for idx, row in enumerate(rows[data_start_row:], start=data_start_row): 
            # Constants removed, will be instance variables
            if len(row) < 16: 
                row += [""] * (16 - len(row))

            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            if not row[self.COL_NO] and not row[self.COL_NAME] and not row[self.COL_ID]:
                # Constants removed, will be instance variables
                continue
            
            name = row[self.COL_NAME]
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            preset_str = row[self.COL_PRESET]
            total_stages = 1
            preset_cnt = 1
            if preset_str:
                 if "," in str(preset_str):
                     preset_cnt = len(str(preset_str).split(','))
                 elif str(preset_str).strip():
                     preset_cnt = 1
            
            # Constants removed, will be instance variables
            try:
                h_val = str(row[self.COL_UPLOAD_CNT]).strip()
                if h_val:
                    if h_val.isdigit():
                        total_stages = max(preset_cnt, int(h_val))
                    elif '/' in h_val:
                        parts = h_val.split('/')
                        if len(parts) == 2 and parts[1].strip().isdigit():
                            total_stages = max(preset_cnt, int(parts[1].strip()))
                    else:
                        total_stages = preset_cnt
                else:
                    total_stages = preset_cnt
            except:
                total_stages = preset_cnt

            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            # Constants removed, will be instance variables
            sched_cols = [self.COL_SCHED_1, self.COL_SCHED_2, self.COL_SCHED_3, self.COL_SCHED_4]
            
            # Constants removed, will be instance variables
            completed_stages_count = 0
            incomplete_stages = [] # (index, date_str or empty)
            last_upload = ""
            
            for i in range(total_stages):
                if i >= len(sched_cols): break
                
                col_idx = sched_cols[i]
                try:
                    val = str(row[col_idx])
                except:
                    val = ""
                    
                cell_val_str = val
                cleaned_val = cell_val_str.replace(" ", "").replace("\n", "").replace("\r", "").replace("\t", "")
                
                # Constants removed, will be instance variables
                if "완료" in cleaned_val or "완료" in cell_val_str:
                     completed_stages_count += 1
                     # 완료 셀 첫 줄의 날짜("YYYY-MM-DD HH:MM\n2주 완료")로 마지막 업로드 일자 추적
                     done_date = self._parse_date_robust(cell_val_str.strip().split("\n")[0])
                     if done_date and done_date > last_upload:
                         last_upload = done_date
                     continue

                date_str = ""
                if len(row) > col_idx:
                    raw_date = row[col_idx]
                    date_str = self._parse_date_robust(raw_date)

                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                incomplete_stages.append((i, date_str))

            is_completed_total = (completed_stages_count >= total_stages)
            remain_cnt_total = total_stages - completed_stages_count
            if remain_cnt_total < 0: remain_cnt_total = 0

            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            is_completed_by_n = False
            try:
                remain_n_val = row[self.COL_REMAIN_CNT]
                if str(remain_n_val).strip() == '0':
                    is_completed_by_n = True
            except:
                pass

            if is_completed_total or is_completed_by_n:
                 # Constants removed, will be instance variables
                 tasks.append({
                    'row_index': idx + 1,
                    'no': row[self.COL_NO],
                    'name': name,
                    'id': row[self.COL_ID],
                    'pw': row[self.COL_PW],
                    'cafe_name': row[self.COL_CAFE_NAME],
                    'board_name': row[self.COL_BOARD_NAME],
                    'period': row[self.COL_PRESET], 
                    'upload_count': str(total_stages),
                    'remain_count': str(remain_n_val) if is_completed_by_n else "0",
                    'file_path': row[self.COL_FILE_PATH],
                    'next_run': "", # 완료됨
                    'last_upload': last_upload,
                    'is_completed': True,
                    'title': row[self.COL_TITLE],
                    'body': "",
                    'current_stage_idx': total_stages - 1 # Last one
                 })
            else:
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                global_missing_files_str = ""
                global_file_exists = True
                folder_path = row[self.COL_FILE_PATH]
                
                stages_to_check = []
                # Constants removed, will be instance variables
                s_name_base = str(preset_str).strip()
                s_arr_all = [s.strip() for s in s_name_base.split(',')] if "," in s_name_base else [s_name_base]
                
                for inc_idx, _ in incomplete_stages:
                    if inc_idx < len(s_arr_all):
                        s_name = s_arr_all[inc_idx]
                        if s_name not in stages_to_check:
                            stages_to_check.append(s_name)
                            
                global_missing_stages = []
                if folder_path and os.path.exists(folder_path):
                    # Constants removed, will be instance variables
                    if folder_path in dir_cache:
                        folder_files = dir_cache[folder_path]
                    else:
                        try:
                            folder_files = [f for f in os.listdir(folder_path) if f.endswith('.txt')]
                            dir_cache[folder_path] = folder_files
                        except:
                            folder_files = []
                            dir_cache[folder_path] = []

                    for s_name in stages_to_check:
                        s_exists = False
                        for fname in folder_files:
                            if f"[{s_name}]" in fname or s_name in fname:
                                s_exists = True
                                break
                        
                        if not s_exists:
                            global_missing_stages.append(s_name)
                else:
                    global_missing_stages = stages_to_check
                    
                global_file_exists = (len(global_missing_stages) == 0)
                global_missing_files_str = ",".join(global_missing_stages)

                # Constants removed, will be instance variables
                has_any_scheduled = any(ds for _, ds in incomplete_stages)
                
                processed_first_pending = False
                
                # Constants removed, will be instance variables
                for stage_idx, date_str in incomplete_stages:
                    
                    should_create = False
                    
                    if date_str:
                         # Constants removed, will be instance variables
                         should_create = True
                    elif not processed_first_pending:
                         # Constants removed, will be instance variables
                         should_create = True
                         processed_first_pending = True
                         
                    if not should_create: continue
                         
                    current_period_name = s_arr_all[stage_idx] if stage_idx < len(s_arr_all) else s_name_base
                    port_val = ""
                    if hasattr(self, 'COL_PORT') and self.COL_PORT is not None and self.COL_PORT < len(row):
                        port_val = str(row[self.COL_PORT]).strip()

                    if date_str: # 예약된 작업 (현재 스테이지만 표시)
                        s_exists = False
                        if folder_path and os.path.exists(folder_path):
                            # Constants removed, will be instance variables
                            if folder_path in dir_cache:
                                folder_files = dir_cache[folder_path]
                            else:
                                try:
                                    folder_files = [f for f in os.listdir(folder_path) if f.endswith('.txt')]
                                    dir_cache[folder_path] = folder_files
                                except:
                                    folder_files = []
                                    dir_cache[folder_path] = []
                            
                            for fname in folder_files:
                                if f"[{current_period_name}]" in fname or current_period_name in fname:
                                    s_exists = True
                                    break
                        missing_files_str = "" if s_exists else current_period_name
                        file_exists = s_exists
                    else: # 대기중씤 작업 (쟾泥 몴떆)
                        file_exists = global_file_exists
                        missing_files_str = global_missing_files_str
                    
                    task = {
                        'row_index': idx + 1,
                        'no': row[self.COL_NO],
                        'name': name,
                        'id': row[self.COL_ID],
                        'pw': row[self.COL_PW],
                        'cafe_name': row[self.COL_CAFE_NAME],
                        'board_name': row[self.COL_BOARD_NAME],
                        'period': row[self.COL_PRESET], 
                        'stage_name': current_period_name, # [異붽] 쁽옱 단계 이름 (삁: '1달')
                        'upload_count': str(total_stages),
                        'remain_count': str(remain_cnt_total), 
                        'file_path': row[self.COL_FILE_PATH],
                        'next_run': date_str,
                        'error': str(row[sched_cols[stage_idx]]).strip() if "에러" in str(row[sched_cols[stage_idx]]) else "",
                        'is_completed': False,
                        'title': row[self.COL_TITLE],
                        'body': "", 
                        'current_stage_idx': stage_idx,
                        'file_exists': file_exists,
                        'missing_files_str': missing_files_str,
                        'port': port_val
                    }
                    tasks.append(task)

        return tasks

    def reset_task(self, row_index, task_id=None):
        """완료된 작업 리셋 (초기 상태로 복구)"""
        try:
            target_row = self._get_verified_row_index(row_index, task_id)
            if not target_row: return False

            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            try:
                preset_str = self.task_sheet.cell(target_row, self.COL_PRESET + 1).value
            except:
                preset_str = ""
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # 4칸을 한 번에 비움 (칸별로 지우다 API 한도에 걸려 일부만 지워지는 문제 방지)
            from gspread.utils import rowcol_to_a1
            sched_cols = [self.COL_SCHED_1, self.COL_SCHED_2, self.COL_SCHED_3, self.COL_SCHED_4]
            a1_range = f"{rowcol_to_a1(target_row, sched_cols[0] + 1)}:{rowcol_to_a1(target_row, sched_cols[-1] + 1)}"
            self.task_sheet.batch_update([{'range': a1_range, 'values': [[""] * len(sched_cols)]}])
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            print(f"Reset task row {target_row}: Cleared schedule columns.")
            return True
            
            # Constants removed, will be instance variables
            
            # Constants removed, will be instance variables
            self.task_sheet.update_cell(target_row, self.COL_REMAIN_CNT + 1, str(total_cnt))
            
            # Constants removed, will be instance variables
            self.task_sheet.update_cell(target_row, self.COL_UPLOAD_CNT + 1, str(total_cnt))
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            return True
        except Exception as e:
            print(f"Error resetting task row {row_index}: {e}")
            return False

    def _get_total_stages(self, row):
        """행의 단계(G열)와 업로드 수(H열)로 총 업로드 횟수 계산 (get_tasks와 동일한 규칙)"""
        preset_str = str(row[self.COL_PRESET]) if len(row) > self.COL_PRESET else ""
        preset_cnt = len(preset_str.split(',')) if "," in preset_str else 1
        h_val = str(row[self.COL_UPLOAD_CNT]).strip() if len(row) > self.COL_UPLOAD_CNT else ""
        if h_val.isdigit():
            return max(preset_cnt, int(h_val))
        if '/' in h_val:
            parts = h_val.split('/')
            if len(parts) == 2 and parts[1].strip().isdigit():
                return max(preset_cnt, int(parts[1].strip()))
        return preset_cnt

    def build_stage_dates(self, preset_str, total_stages, first_dt):
        """1차 시각을 기준으로 1~4차 일정 문자열 4개 생성 (update_date_manual과 같은 주기 계산)"""
        preset_str = str(preset_str or "").strip()
        periods = [p.strip() for p in preset_str.split(',')] if preset_str else []
        p0 = periods[0] if periods else "2주"
        base_date = first_dt - timedelta(days=self.get_days_from_period(p0))

        dates = []
        for i in range(4):
            if i >= total_stages:
                dates.append("")
            elif i == 0:
                dates.append(first_dt.strftime("%Y-%m-%d %H:%M"))
            else:
                p_name = periods[i] if i < len(periods) else (periods[-1] if periods else "2주")
                target = base_date + timedelta(days=self.get_days_from_period(p_name))
                target = target.replace(hour=random.randint(10, 20), minute=random.randint(0, 59))
                dates.append(target.strftime("%Y-%m-%d %H:%M"))
        return dates

    def bulk_reset_and_schedule(self, plans):
        """완료 작업 여러 개를 리셋하고 1~4차 일정을 기입 (읽기 1회 + 쓰기 1회로 처리해 API 한도 초과/부분 삭제 방지)
        plans: [{'row_index', 'id', 'cafe_name', 'board_name', 'dates'}] (dates: build_stage_dates로 만든 1~4차 일정)
        반환: {row_index: (성공여부, 일정목록 또는 실패사유)}
        """
        from gspread.utils import rowcol_to_a1
        results = {}
        rows = self.task_sheet.get_all_values()
        sched_cols = [self.COL_SCHED_1, self.COL_SCHED_2, self.COL_SCHED_3, self.COL_SCHED_4]
        data = []

        for plan in plans:
            r = plan['row_index']
            row = list(rows[r - 1]) if r - 1 < len(rows) else []
            row += [""] * (max(sched_cols + [self.COL_REMAIN_CNT]) + 1 - len(row))

            # 같은 아이디가 여러 행에 있을 수 있으므로 아이디+카페명+게시판으로 행 확인
            if (row[self.COL_ID] != plan['id'] or row[self.COL_CAFE_NAME] != plan['cafe_name']
                    or row[self.COL_BOARD_NAME] != plan['board_name']):
                results[r] = (False, "행 정보 불일치 (시트가 변경됨)")
                continue
            if str(row[self.COL_REMAIN_CNT]).strip() != '0':
                results[r] = (False, "이미 완료 상태가 아님")
                continue

            dates = plan['dates']
            a1_range = f"{rowcol_to_a1(r, sched_cols[0] + 1)}:{rowcol_to_a1(r, sched_cols[-1] + 1)}"
            data.append({'range': a1_range, 'values': [dates]})
            results[r] = (True, dates)

        if data:
            try:
                self.task_sheet.batch_update(data)
            except Exception as e:
                # 한 번에 쓰므로 실패 시 어떤 행도 변경되지 않음
                return {r: (False, f"시트 쓰기 실패: {e}") if ok else (ok, v) for r, (ok, v) in results.items()}
        return results

    def update_ports_bulk(self, port_updates):
        """포트 번호를 일괄 업데이트 (API 1회 호출)
        port_updates: dict {row_index: port_number}
        """
        try:
            cells_to_update = []
            for row_idx, port_num in port_updates.items():
                a1_range = gspread.utils.rowcol_to_a1(row_idx, self.COL_PORT + 1)
                cells_to_update.append({
                    'range': a1_range,
                    'values': [[str(port_num)]]
                })
            
            if cells_to_update:
                self.task_sheet.batch_update(cells_to_update)
                print(f"Updated {len(cells_to_update)} port numbers in Google Sheet.")
        except Exception as e:
            print(f"Error updating ports: {e}")

    def force_complete_task(self, row_index, task_id=None):
        """작업을 강제로 완료 처리"""
        try:
            target_row = self._get_verified_row_index(row_index, task_id)
            if not target_row: return False
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            return True
        except Exception as e:
            print(f"Error forcing complete task row {row_index}: {e}")
            return False

    def log_result(self, task, url, when=None):
        """작업로그 시트에 기록 추가 (A열 공란, B열부터 입력)
        실패 기록일 때는 url 자리에 실패 이유, when에 업로드 시도 시각(datetime)을 넘김"""
        try:
            if not getattr(self, 'log_sheet', None):
                return
            now = (when or datetime.now()).strftime("%Y-%m-%d %H:%M:%S")

            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            remain_str = task.get('upload_count', '')
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            try:
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                b_col = self.log_sheet.col_values(2)
                next_row = len(b_col) + 1
            except:
                next_row = 1

            row_data = [
                task.get('name', ''),      # B (이름)
                task.get('id', ''),        # C (아이디)
                task.get('cafe_name', ''), # D (카페명)
                task.get('board_name', ''), # E (게시판)
                remain_str,                # F (남은 업로드 수)
                url,                       # G (URL)
                now                        # H (날짜)
            ]
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            # Constants removed, will be instance variables
            range_str = f"B{next_row}:H{next_row}"
            print(f"DEBUG: Logging to {range_str}: {row_data}")
            self.log_sheet.update(range_str, [row_data])
            
        except Exception as e:
            print(f"Log Error: {e}")

    # Constants removed, will be instance variables

    # Constants removed, will be instance variables

    def get_logged_urls(self, task_id, cafe_name, limit=30):
        """작업로그에서 이 아이디가 이 카페에 올린 글 주소 (최근 것부터, '삭제'로 확인된 글 제외)"""
        try:
            urls = []
            for row in self.log_sheet.get_all_values():
                row = row + [""] * (9 - len(row))
                url = row[6].strip()
                if (task_id and row[2].strip() == str(task_id).strip() and row[3].strip() == str(cafe_name).strip()
                        and url.startswith("https://cafe.naver.com/") and row[8].strip() != "삭제" and url not in urls):
                    urls.append(url)
            return urls[::-1][:limit]
        except Exception as e:
            print(f"작업로그에서 예전 글 주소를 읽지 못함: {e}")
            return []

    def get_stage_index(self, preset_name, current_remain_str, total_cnt_str):
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        try:
             remain = int(current_remain_str)
             total = int(total_cnt_str)
        except:
             return 1
             
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        current_stage = total - remain + 1
        return current_stage

    def get_current_period_name(self, preset_name, current_remain_str, total_cnt_str):
        if not preset_name: return None
        
        idx = self.get_stage_index(preset_name, current_remain_str, total_cnt_str) - 1
        # Constants removed, will be instance variables
        
        # Constants removed, will be instance variables
        periods = []
        if "," in preset_name:
             periods = [p.strip() for p in preset_name.split(',')]
        else:
             periods = [preset_name.strip()]
             
        if idx < 0: idx = 0
        if idx >= len(periods): idx = len(periods) - 1
        
        return periods[idx]

    def get_remaining_periods(self, preset_name, current_remain_str, total_cnt_str):
        """남은 주쇨린 臾몄옄뿴 諛섑솚 (삁: '2주,한달' -> 1단계 완료 떆 '한달' 諛섑솚)"""
        if not preset_name: return ""
        
        idx = self.get_stage_index(preset_name, current_remain_str, total_cnt_str) - 1
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        
        periods = []
        if "," in preset_name:
             periods = [p.strip() for p in preset_name.split(',')]
        else:
             periods = [preset_name.strip()]
             
        if idx < 0: idx = 0
        
        # Constants removed, will be instance variables
        remaining = periods[idx:]
        return ",".join(remaining)

    def get_body_for_stage(self, task, stage):
        """단계별 본문 텍스트 반환 (1 -> body_1, 2 -> body_2 ...)"""
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        
        try:
            stage_idx = int(stage)
        except:
             stage_idx = 1
             
        key = f"body_{stage_idx}"
        return task.get(key, "")

    def get_days_from_period(self, p_name):
        """Parse period string dynamically (e.g., '7개월', '1년') to return offset days."""
        if not p_name:
            return 14
        
        p_str = str(p_name).strip()
        
        # Constants removed, will be instance variables
        if p_str in getattr(self, 'PERIOD_MAP', {}):
            return self.PERIOD_MAP[p_str]
            
        # Constants removed, will be instance variables
        import re
        match = re.search(r'(\d+)(주|일|개월|달|년)', p_str)
        if match:
            num = int(match.group(1))
            unit = match.group(2)
            if unit == '주': return num * 7
            elif unit == '일': return num
            elif unit in ['개월', '달']: return num * 30
            elif unit == '년': return num * 365
            
        return 14

    def is_stage_completed(self, row_index, task_id, stage_index):
        """해당 단계 일정 칸(J~M)이 시트에서 현재 '완료'인지 확인 (읽기 실패 시 False)"""
        try:
            sched_cols = [self.COL_SCHED_1, self.COL_SCHED_2, self.COL_SCHED_3, self.COL_SCHED_4]
            if stage_index is None or not (0 <= stage_index < len(sched_cols)):
                return False
            target_row = self._get_verified_row_index(row_index, task_id)
            if not target_row:
                return False
            val = self.task_sheet.cell(target_row, sched_cols[stage_index] + 1).value
            return "완료" in str(val or "")
        except Exception as e:
            print(f"완료 여부 확인 실패 (Row {row_index}): {e}")
            return False

    def is_first_post(self, row_index, task_id, stage_index):
        """이번 일정의 맨 처음 글인지 확인 (리셋된 작업 포함): 일정 칸(J~M)에 '완료'가 하나도 없으면 True.
        시트를 읽지 못하면 1차 칸인지로 판단"""
        try:
            target_row = self._get_verified_row_index(row_index, task_id)
            if target_row:
                row = self.task_sheet.row_values(target_row)
                cols = [self.COL_SCHED_1, self.COL_SCHED_2, self.COL_SCHED_3, self.COL_SCHED_4]
                return not any("완료" in str(row[c]) for c in cols if c < len(row))
        except Exception as e:
            print(f"첫 글 여부 확인 실패 (Row {row_index}): {e}")
        return stage_index == 0

    def _sched_cell_a1(self, row_index, task_id, stage_index):
        """해당 단계 일정 칸(J~M)의 A1 주소 (못 찾으면 None)"""
        sched_cols = [self.COL_SCHED_1, self.COL_SCHED_2, self.COL_SCHED_3, self.COL_SCHED_4]
        if stage_index is None or not (0 <= stage_index < len(sched_cols)):
            return None
        target_row = self._get_verified_row_index(row_index, task_id)
        if not target_row:
            return None
        return gspread.utils.rowcol_to_a1(target_row, sched_cols[stage_index] + 1)

    def mark_captcha(self, row_index, task_id, stage_index, note):
        """사전 로그인 중 캡챠가 떴을 때 예약 일정은 그대로 두고, 일정 칸을 빨간 굵은 글씨 + 메모로 표시"""
        try:
            a1 = self._sched_cell_a1(row_index, task_id, stage_index)
            if not a1: return
            self.task_sheet.insert_note(a1, note)
            self.task_sheet.format(a1, {"textFormat": {"bold": True, "foregroundColor": {"red": 0.9, "green": 0.1, "blue": 0.1}}})
        except Exception as e:
            print(f"캡챠 표시 실패 (Row {row_index}): {e}")

    def update_captcha_summary(self, text):
        """1행 O1 칸에 캡챠 실패 목록 기록 (내용이 바뀐 경우만 쓰기, 메일 알림 스크립트가 이 칸을 읽음)"""
        if getattr(self, '_last_captcha_summary', None) == text:
            return
        try:
            self.task_sheet.update_acell("O1", text)
            self._last_captcha_summary = text
        except Exception as e:
            print(f"캡챠 요약(O1) 기록 실패: {e}")

    def clear_captcha_mark(self, row_index, task_id, stage_index):
        """로그인이 확인되면 mark_captcha로 남긴 메모/빨간 글씨를 지움 (캡챠 메모가 있을 때만, 지웠으면 True)"""
        try:
            a1 = self._sched_cell_a1(row_index, task_id, stage_index)
            if not a1: return False
            if "캡챠" not in (self.task_sheet.get_note(a1) or ""):
                return False
            self.task_sheet.clear_note(a1)
            self.task_sheet.format(a1, {"textFormat": {"bold": False, "foregroundColor": {"red": 0, "green": 0, "blue": 0}}})
            return True
        except Exception as e:
            print(f"캡챠 표시 해제 실패 (Row {row_index}): {e}")
            return False

    def restore_schedule_cell(self, row_index, task_id, stage_index, date_str):
        """캡챠 에러로 덮어쓴 일정 칸을 예약 날짜로 되돌림 (그 칸만 쓰고 이후 단계 일정은 건드리지 않음, 메모/빨간 글씨도 지움)"""
        try:
            a1 = self._sched_cell_a1(row_index, task_id, stage_index)
            if not a1: return False
            current = str(self.task_sheet.acell(a1).value or "")
            if "캡챠" not in current:
                return False # 그 사이 다른 PC/사용자가 일정을 바꿔둠
            self.task_sheet.update_acell(a1, date_str)
            try:
                self.task_sheet.clear_note(a1)
                self.task_sheet.format(a1, {"textFormat": {"bold": False, "foregroundColor": {"red": 0, "green": 0, "blue": 0}}})
            except Exception:
                pass
            return True
        except Exception as e:
            print(f"캡챠 일정 복구 실패 (Row {row_index}): {e}")
            return False

    def update_date_manual(self, row_index, date_str, task_id=None, stage_index=None, task_data=None):
        """사용자가 수동으로 예약 날짜를 지정했을 때 호출됨. 향후 단계 연쇄 자동 계산 포함"""
        try:
            target_row = self._get_verified_row_index(row_index, task_id)
            if not target_row: return

            # Constants removed, will be instance variables
            if stage_index is not None:
                sched_cols = [self.COL_SCHED_1, self.COL_SCHED_2, self.COL_SCHED_3, self.COL_SCHED_4]
                if stage_index < len(sched_cols):
                    col_idx = sched_cols[stage_index]
                    
                    # Constants removed, will be instance variables
                    print(f"\n[AUTO-SCHEDULER] Setting Stage {stage_index+1} for Row {target_row} to {date_str} (Col {col_idx+1})")
                    try:
                        self.task_sheet.update_cell(target_row, col_idx + 1, date_str)
                    except Exception as e:
                        print(f"[AUTO-SCHEDULER] Error writing first base date! : {e}")
                    
                    if date_str:
                        # Constants removed, will be instance variables
                        if "뿉윭" in date_str or "실패" in date_str or "에러" in date_str:
                            return
                            
                        # Constants removed, will be instance variables
                        row_vals = self.task_sheet.row_values(target_row)
                        preset_str = row_vals[self.COL_PRESET] if len(row_vals) > self.COL_PRESET else ""
                        
                        # Constants removed, will be instance variables
                        preset_cnt = 1
                        if preset_str:
                            if "," in str(preset_str):
                                preset_cnt = len(str(preset_str).split(','))
                        
                        total_stages = preset_cnt
                        try:
                            h_val = str(row_vals[self.COL_UPLOAD_CNT]).strip() if len(row_vals) > self.COL_UPLOAD_CNT else ""
                            if h_val:
                                if h_val.isdigit():
                                    total_stages = max(preset_cnt, int(h_val))
                                elif '/' in h_val:
                                    parts = h_val.split('/')
                                    if len(parts) == 2 and parts[1].strip().isdigit():
                                        total_stages = max(preset_cnt, int(parts[1].strip()))
                        except:
                            pass
                        periods = []
                        if preset_str:
                            if "," in preset_str:
                                periods = [p.strip() for p in preset_str.split(',')]
                            else:
                                periods = [preset_str.strip()]
                        
                        norm_date = self._parse_date_robust(date_str)
                        current_date_obj = datetime.strptime(norm_date, "%Y-%m-%d %H:%M") if len(norm_date) > 10 else datetime.strptime(norm_date, "%Y-%m-%d")
                        
                        current_p_name = periods[stage_index] if stage_index < len(periods) else "2주"
                        current_days = self.get_days_from_period(current_p_name)
                        base_surgery_date = current_date_obj - timedelta(days=current_days)
                        
                        # Constants removed, will be instance variables
                        # Constants removed, will be instance variables
                        update_values = [""] * 4
                        for i in range(len(sched_cols)):
                            c_idx = sched_cols[i]
                            if c_idx < len(row_vals):
                                update_values[i] = str(row_vals[c_idx])

                        # Constants removed, will be instance variables
                        # Constants removed, will be instance variables
                        for i in range(len(sched_cols)):
                            if i < stage_index:
                                continue # 씠쟾 뒪뀒씠吏뒗 嫄대뱶由ъ 븡쓬 (긽깭 蹂댁〈)
                            
                            # Constants removed, will be instance variables
                            if i >= total_stages:
                                update_values[i] = ""
                                continue

                            # Constants removed, will be instance variables
                            p_name = periods[i] if i < len(periods) else (periods[-1] if periods else "2주")
                            days_offset = self.get_days_from_period(p_name)
                            target_date = base_surgery_date + timedelta(days=days_offset)
                            
                            if i == stage_index:
                                # Constants removed, will be instance variables
                                target_date_str = date_str
                            else:
                                # Constants removed, will be instance variables
                                rand_hour = random.randint(10, 20)
                                rand_minute = random.randint(0, 59)
                                target_date = target_date.replace(hour=rand_hour, minute=rand_minute)
                                target_date_str = target_date.strftime("%Y-%m-%d %H:%M")
                                
                            update_values[i] = target_date_str

                        # Constants removed, will be instance variables
                        range_name = f"J{target_row}:M{target_row}"
                        try:
                            # Constants removed, will be instance variables
                            self.task_sheet.update(range_name, [update_values])
                            print(f"[AUTO-SCHEDULER] Batch update Success for range {range_name}")
                        except Exception as e:
                            print(f"[AUTO-SCHEDULER] Batch update FAILED: {e}")
                    
                    # Constants removed, will be instance variables
                    # Constants removed, will be instance variables
                    # Constants removed, will be instance variables
                    # Constants removed, will be instance variables
                    # Constants removed, will be instance variables
                    # Constants removed, will be instance variables
                        
                    return

            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
        except Exception as e:
            print(f"[AUTO-SCHEDULER] Critical Exception inside update_date_manual: {e}")


    def decrement_upload_count(self, row_index, current_count_str, task_id=None, stage_index=None):
        """남은 업로드 카운트 차감 (F열 업데이트, H열 유지) -> 이제 스케줄 관리"""
        target_row = self._get_verified_row_index(row_index, task_id)
        if not target_row: return False, None
        
        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        total_stages = 1
        preset_cnt = 1
        preset_str = ""
        try:
            preset_str = self.task_sheet.cell(target_row, self.COL_PRESET + 1).value
            if preset_str:
                if "," in str(preset_str):
                    preset_cnt = len(str(preset_str).split(','))
                elif str(preset_str).strip():
                    preset_cnt = 1
            
            h_val = self.task_sheet.cell(target_row, self.COL_UPLOAD_CNT + 1).value
            if h_val:
                if str(h_val).isdigit():
                    total_stages = max(preset_cnt, int(str(h_val)))
                elif '/' in str(h_val):
                    parts = str(h_val).split('/')
                    if len(parts) == 2 and parts[1].strip().isdigit():
                        total_stages = max(preset_cnt, int(parts[1].strip()))
                else:
                    total_stages = preset_cnt
            else:
                total_stages = preset_cnt
        except:
             total_stages = preset_cnt

        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        
        # Constants removed, will be instance variables
        sched_cols = [getattr(self, f'COL_SCHED_{i+1}', 9+i) for i in range(4)]
        
        current_stage_idx = -1
        last_date_str = ""
        
        # Constants removed, will be instance variables
        row_vals = self.task_sheet.row_values(target_row)
        
        if stage_index is not None:
             # Constants removed, will be instance variables
             current_stage_idx = stage_index
             target_col_idx = sched_cols[current_stage_idx]
             
             if target_col_idx < len(row_vals):
                 val = str(row_vals[target_col_idx])
                 last_date_str = val.split('\n')[0].strip()
        else:
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            for i in range(total_stages):
                 if i >= len(sched_cols): break
                 c_idx = sched_cols[i]
                 
                 if c_idx < len(row_vals):
                     val = str(row_vals[c_idx])
                 else:
                     val = ""
                     
                 if "완료" not in val:
                     # Constants removed, will be instance variables
                     current_stage_idx = i
                     last_date_str = val.split('\n')[0].strip() # 날짜
                     break
            
        if current_stage_idx == -1:
             # Constants removed, will be instance variables
             return True, "완료"

        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        
        # Constants removed, will be instance variables
        periods = []
        if "," in str(preset_str):
            periods = [p.strip() for p in str(preset_str).split(',')]
        elif str(preset_str).strip():
            periods = [str(preset_str).strip()]
            
        current_period_name = ""
        if current_stage_idx < len(periods):
            current_period_name = periods[current_stage_idx]
            
        # Constants removed, will be instance variables
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
        new_text = f"{now_str}\n{current_period_name} 완료"
        
        target_col_idx = sched_cols[current_stage_idx]
        self._safe_update_cell(target_row, target_col_idx + 1, new_text)
        print(f"Marked Stage {current_stage_idx+1} ({current_period_name}) as Done for row {target_row}")

        # Constants removed, will be instance variables
        # Constants removed, will be instance variables
        
        # Constants removed, will be instance variables
        current_date_obj = datetime.now()
        
        # Constants removed, will be instance variables
        current_days = self.get_days_from_period(current_period_name)
        base_surgery_date = current_date_obj - timedelta(days=current_days)
        
        # Constants removed, will be instance variables
        start_next_idx = current_stage_idx + 1
        
        updates_made = 0
        
        for next_idx in range(start_next_idx, total_stages):
             if next_idx >= len(sched_cols): break 
             
             # Constants removed, will be instance variables
             p_idx = next_idx
             
             p_name = "2주" # default
             if p_idx < len(periods):
                 p_name = periods[p_idx]
             elif periods:
                 p_name = periods[-1] # 마지막 주기 반복 (예: 1달, 1달, 1달...)
                 
             days = self.get_days_from_period(p_name) 
             
             # Constants removed, will be instance variables
             next_date_obj = base_surgery_date + timedelta(days=days)
             
             # Constants removed, will be instance variables
             rand_hour = random.randint(10, 20)
             rand_minute = random.randint(0, 59)
             next_date_obj = next_date_obj.replace(hour=rand_hour, minute=rand_minute)
             
             next_date_str = next_date_obj.strftime("%Y-%m-%d %H:%M")
             
             # Constants removed, will be instance variables
             target_col_idx = sched_cols[next_idx]
             
             # Constants removed, will be instance variables
             self._safe_update_cell(target_row, target_col_idx + 1, next_date_str)
             print(f"Scheduled Stage {next_idx+1} ({p_name}) at {next_date_str} (Based on {base_surgery_date.strftime('%Y-%m-%d')})")
             
             updates_made += 1

        return True, str(total_stages - (current_stage_idx + 1))

    def _safe_update_cell(self, row, col, value):
        """안전한 셀 업데이트 (재시도 로직 포함)"""
        import time
        for attempt in range(3):
            try:
                # Constants removed, will be instance variables
                # Constants removed, will be instance variables
                self.task_sheet.update_cell(row, col, value)
                return True
            except Exception as e:
                print(f"Update failed (Attempt {attempt+1}/3): {e}")
                time.sleep(1 + attempt) # Exponential backoff
        return False
        return True, str(total_stages - (current_stage_idx + 1))

    def _calculate_next_date(self, period_name):
        """주기 이름에 따라 다음 예약 날짜를 계산하여 문자열로 반환"""
        days = self.PERIOD_MAP.get(period_name, 0)
        
        if days == 0:
            print(f"Unknown period name for days map: {period_name}")
            return None

        next_date = datetime.now() + timedelta(days=days)
        return next_date.strftime("%Y-%m-%d %H:%M")

    def update_next_run(self, row_index, preset_str, current_count_str, task_id=None):
        """다음 예약일 계산 및 업데이트 - Disbaled (Handled in decrement)"""
        return
            
        try:
            # Constants removed, will be instance variables
            remain = int(current_count_str) 
            
            # Constants removed, will be instance variables
            periods = []
            if "," in preset_str:
                periods = [p.strip() for p in preset_str.split(',') if p.strip()]
            elif preset_str.strip():
                periods = [preset_str.strip()]
                
            total = len(periods)
            if total == 0: total = 1
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            completed_idx = total - remain - 1 # 방금 완료한 인덱스?
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            # Constants removed, will be instance variables
            
            if completed_idx < 0: completed_idx = 0
            if completed_idx >= len(periods): 
                # Constants removed, will be instance variables
                return
            
            period_name = periods[completed_idx]
            next_date_str = self._calculate_next_date(period_name)
            
            if next_date_str:
                self.task_sheet.update_cell(target_row, self.COL_NEXT_RUN + 1, next_date_str)
                print(f"Updated Next Run for Row {row_index}: {next_date_str} ({period_name} after)")
            
        except Exception as e:
            print(f"Update Next Run Error: {e}")

 