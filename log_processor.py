import re
import os
import pandas as pd
import math
from datetime import datetime
from typing import List, Dict, Optional, Pattern

class LogSplitter:
    def __init__(self, input_path: str, output_dir: str, num_parts: int = 1000):
        self.input_path = input_path
        self.output_dir = output_dir
        self.num_parts = num_parts
        
        # 預編譯 Regex 以提升效能
        # 針對常見的 Combined Log Format
        self.log_pattern = re.compile(
            r'(?P<ip>\d+\.\d+\.\d+\.\d+).*?\['
            r'(?P<time>.*?)\] "(?P<request>.*?)" '
            r'(?P<status>\d+) (?P<size>\d+|-) "(?P<referrer>.*?)" "(?P<ua>.*?)"'
        )
        # 用於快速判斷行首是否為 IP (過濾雜訊)
        self.start_pattern = re.compile(rb"^(\d{1,3}\.){3}\d{1,3}\s")

    def _count_total_lines(self) -> int:
        """計算符合規則的總行數"""
        print("📊 正在統計總行數 (這可能需要一點時間)...")
        count = 0
        with open(self.input_path, "rb") as f:
            for line in f:
                if self.start_pattern.match(line):
                    count += 1
        return count

    def _parse_line(self, line_bytes: bytes) -> Optional[Dict]:
        """解析單行 Log"""
        try:
            line_str = line_bytes.decode("utf-8", errors="ignore")
            match = self.log_pattern.search(line_str)
            
            if not match:
                return None

            data = match.groupdict()
            
            # 進一步解析 Request (Method + URL)
            request_parts = data["request"].split(" ")
            method = request_parts[0] if len(request_parts) > 0 else "-"
            url = request_parts[1] if len(request_parts) > 1 else "-"

            return {
                "IP": data["ip"],
                "Time": data["time"],
                "Method": method,
                "URL": url,
                "Status": data["status"],
                "Size": data["size"],
                "Referrer": data["referrer"],
                "User-Agent": data["ua"]
            }
        except Exception:
            return None

    def _save_chunk(self, rows: List[Dict], part_num: int):
        """將資料儲存為 Excel"""
        if not rows:
            return
            
        df = pd.DataFrame(rows)
        filename = f"access_part_{part_num:04d}.xlsx" # 使用 padding 讓檔名排序更整齊
        output_path = os.path.join(self.output_dir, filename)
        
        try:
            # 檢查 Excel 行數限制 (Excel 最大 1,048,576 行)
            if len(df) > 1000000:
                print(f"⚠️ 警告: Part {part_num} 資料量 ({len(df)}) 接近 Excel 上限，建議改用 CSV。")
            
            df.to_excel(output_path, index=False)
            print(f"✅ 已儲存: {filename} (共 {len(rows)} 筆)")
        except Exception as e:
            print(f"❌ 儲存失敗 Part {part_num}: {e}")

    def process(self):
        """執行切割流程"""
        if not os.path.exists(self.input_path):
            print(f"❌ 錯誤: 找不到檔案 {self.input_path}")
            return

        os.makedirs(self.output_dir, exist_ok=True)

        # 1. 統計總數
        total_logs = self._count_total_lines()
        if total_logs == 0:
            print("⚠️ 未發現符合格式的 Log 資料。")
            return

        logs_per_part = math.ceil(total_logs / self.num_parts)
        print(f"📈 總筆數: {total_logs}")
        print(f"📦 預計分割: {self.num_parts} 份 (每份約 {logs_per_part} 筆)")
        print("-" * 30)

        # 2. 開始處理
        current_part = 1
        current_rows = []
        processed_count = 0
        
        with open(self.input_path, "rb") as f:
            for line in f:
                if self.start_pattern.match(line):
                    parsed_data = self._parse_line(line)
                    if parsed_data:
                        current_rows.append(parsed_data)
                    
                    processed_count += 1

                    # 達到每份的數量限制，進行存檔
                    if len(current_rows) >= logs_per_part:
                        self._save_chunk(current_rows, current_part)
                        current_rows = [] # 清空緩衝區
                        current_part += 1
                        
                        # 若已達到預定份數，剩下的全部放入最後一份 (避免因為除不盡產生第 1001 份)
                        if current_part > self.num_parts:
                            break

        # 3. 處理剩餘資料
        if current_rows:
            # 如果因為邏輯關係 current_part 已經超過 num_parts，則併入最後一份 (或是存為額外一份，視需求而定)
            # 這裡選擇存為最後一份
            save_part = min(current_part, self.num_parts)
            self._save_chunk(current_rows, save_part)

        print("\n🎉 全部完成！")

# ===============================
# 執行區塊
# ===============================
if __name__ == "__main__":
    # 這裡可以改為從 argparse 讀取參數
    INPUT_FILE = r"access.log"  # 範例路徑
    OUTPUT_DIR = r"output_split"
    NUM_PARTS = 10

    # 為了測試方便，若檔案不存在會提示
    if not os.path.exists(INPUT_FILE):
        print(f"💡 提示: 請確認 '{INPUT_FILE}' 存在，或修改程式碼中的路徑。")
        # 建立一個假檔案供測試用 (可選)
        # with open(INPUT_FILE, "w") as f: f.write('127.0.0.1 - - [14/Dec/2025:10:00:00 +0000] "GET /index.html HTTP/1.1" 200 1024 "-" "Mozilla/5.0"\n' * 100)

    processor = LogSplitter(INPUT_FILE, OUTPUT_DIR, NUM_PARTS)
    processor.process()
