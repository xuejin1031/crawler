# 司法院民事判決爬蟲

這個 Python 程式使用 Selenium 從[司法院裁判書查詢系統](https://judgment.judicial.gov.tw/)擷取公開的民事判決資料，並輸出到 `all.xlsx`，也可以批次寫入 MySQL。

## 功能

- 執行時選擇民國年度，例如 `113`。
- 依月份爬取該年度 1 月至 12 月。
- 從內建的裁判案由清單選擇一個或多個案由。
- 支援輸入多個案由編號，例如 `1,3,10`。
- 支援輸入 `all`，爬取全部案由。
- 自動擷取裁判字號、日期、案由、連結、判決內文、主文與法官姓名。
- 以裁判連結去重，避免翻頁或不同案由查詢時重複保存。
- 輸出 Excel，並移除 Excel 不允許的控制字元。
- 可選擇將資料批次寫入 MySQL。

## 安裝依賴

```bash
pip install selenium beautifulsoup4 pandas openpyxl mysqlclient webdriver-manager
```

另外需要安裝 Google Chrome。程式會透過 `webdriver-manager` 取得 ChromeDriver；若系統權限阻擋自動管理 Driver，請改用本機可執行的 ChromeDriver 路徑。

## 設定 MySQL

程式不在原始碼中保存帳號、密碼或主機資訊，請在執行前設定環境變數。

### PowerShell

```powershell
$env:CRAWLER_DB_HOST = "your-db-host"
$env:CRAWLER_DB_PORT = "3306"
$env:CRAWLER_DB_USER = "your-db-user"
$env:CRAWLER_DB_PASSWORD = "your-db-password"
$env:CRAWLER_DB_NAME = "your-database"
python crawler.py
```

### Linux/macOS

```bash
export CRAWLER_DB_HOST="your-db-host"
export CRAWLER_DB_PORT="3306"
export CRAWLER_DB_USER="your-db-user"
export CRAWLER_DB_PASSWORD="your-db-password"
export CRAWLER_DB_NAME="your-database"
python crawler.py
```

請勿將含有實際值的 `.env` 或資料庫密碼提交到 Git。`.gitignore` 已排除 `.env`、虛擬環境、`__pycache__` 與輸出的 `all.xlsx`。

## 執行流程

執行：

```bash
python crawler.py
```

程式會先要求輸入年度：

```text
請輸入要爬取的民國年度（例如 113）：113
```

接著顯示案由編號。可以輸入：

```text
請選擇裁判案由：1
```

也可以複選：

```text
請選擇裁判案由：1,3,10
```

輸入 `all` 會選取全部案由。每個選定案由都會搜尋該年度的 1 至 12 月，因此全部案由可能需要很長時間，也可能產生大量請求。

## 搜尋條件

- 案件類別：民事 (`V`)
- `jud_title`：使用者選擇的裁判案由
- `jud_jmain`：`判決`
- 日期：所選民國年度的每個月份

如果某個月份沒有符合條件的案件，程式會略過該月份，不代表整個爬蟲失敗。

## 輸出欄位

`all.xlsx` 會包含：

1. 裁判字號
2. 裁判日期
3. 裁判案由
4. 連結
5. 內文
6. 主文
7. 法官姓名

Excel 使用 `.xlsx` 格式，中文資料會以 Unicode 保存，不需要另外指定 CSV 編碼。

## MySQL 注意事項

- 目標資料表與欄位必須先建立。
- 請先確認 `crawler.py` 內 SQL 的資料表名稱符合實際資料庫；範例中的資料表名稱是佔位文字。
- `id` 會從資料表目前的最大值往後編號。
- 執行前請確認資料庫環境變數已設定，否則資料庫寫入會失敗。

## 注意事項

- 本程式只處理公開資訊，請遵守網站使用條款及合理請求頻率。
- 全年加上多個案由時，搜尋量會明顯增加。
- 請確認 Chrome、ChromeDriver、Python 套件及網路連線正常。
- 程式會在完成爬取後輸出 Excel，再嘗試寫入 MySQL。
