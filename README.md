# Python Log Splitter & Converter

這是一個高效的 Python 工具，專門設計用來處理與分析大型 Web Access Log (如 Apache 或 Nginx logs)。它可以將巨大的 Log 檔案自動解析並切割成多個較小的 Excel 檔案，方便後續的數據分析與查看。

## ✨ 功能特點

*   **自動切割 (Log Splitting)**：將巨大的 Log 檔案平均切割成指定數量的部分 (例如 1000 份)，解決 Excel 無法開啟過大檔案的問題。
*   **智慧解析 (Smart Parsing)**：使用 Regular Expression 自動解析 Log 內容，提取關鍵欄位：
    *   IP Address
    *   Time (時間)
    *   Method (請求方法，如 GET, POST)
    *   URL (請求路徑)
    *   Status Code (狀態碼)
    *   Size (回應大小)
    *   Referrer (來源頁面)
    *   User-Agent (使用者瀏覽器資訊)
*   **Excel 輸出**：將解析後的結構化資料轉換為易於閱讀的 Excel (`.xlsx`) 格式。
*   **記憶體優化**：採用分批處理 (Chunk Processing) 機制，讀取一部分寫入一部分，避免一次讀取過大檔案導致記憶體不足 (OOM)。
*   **檔名排序**：輸出的檔案名稱包含補零編號 (如 `access_part_0001.xlsx`)，方便在資料夾中排序與管理。

## 🛠️ 安裝需求

確保您的環境已安裝 Python 3.6 或以上版本。

本專案依賴以下 Python 套件，請使用 pip 安裝：

```bash
pip install pandas openpyxl
```

## 🚀 使用方法

### 1. 準備環境與檔案
將您的 Access Log 檔案準備好 (例如 `access.log`)。

### 2. 設定參數
打開 `log_processor.py` 檔案，捲動到底部的 `if __name__ == "__main__":` 區塊，根據您的需求修改以下變數：

```python
if __name__ == "__main__":
    # 輸入檔案路徑 (請修改這裡)
    INPUT_FILE = r"C:\Users\User\Downloads\access.log"
    
    # 輸出資料夾路徑 (切割後的檔案會放在這裡)
    OUTPUT_DIR = r"C:\Users\User\Downloads\split_output"
    
    # 要切成幾份
    NUM_PARTS = 1000

    processor = LogSplitter(INPUT_FILE, OUTPUT_DIR, NUM_PARTS)
    processor.process()
```

### 3. 執行程式
在終端機 (Terminal) 或命令提示字元 (CMD) 中執行：

```bash
python log_processor.py
```

### 4. 查看結果
程式執行期間會顯示進度。完成後，您可以在設定的 `OUTPUT_DIR` 資料夾中找到切割好的 Excel 檔案。

## 📝 程式運作邏輯

1.  **統計總行數**：程式首先會快速掃描整個檔案，計算符合 Log 格式的總筆數。
2.  **計算分割大小**：根據 `總筆數 / 切割份數` 計算每一個 Excel 檔案應包含多少筆資料。
3.  **逐行解析與寫入**：
    *   使用 Regex 提取每一行的欄位資訊。
    *   將資料暫存於記憶體列表。
    *   當暫存資料達到預定數量時，立即寫入一個 Excel 檔案並清空記憶體，確保執行效率。

## 📂 專案結構

```
.
├── log_processor.py    # 主要處理程式
└── README.md           # 說明文件
```

## ⚠️ 注意事項

*   **Excel 行數限制**：單一 Excel 工作表最大支援 1,048,576 列。如果您的單份切割量超過此限制，程式會發出警告，建議增加 `NUM_PARTS` (切割份數) 來減少單檔大小。
*   **編碼**：預設使用 `utf-8` 解碼 Log 檔案，並忽略解碼錯誤 (`errors="ignore"`) 以防止程式中斷。

