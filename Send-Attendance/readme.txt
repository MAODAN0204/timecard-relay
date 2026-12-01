幫你整理了一份完整的 `README.md`，涵蓋架構說明、檔案清單、設定方式、動態主旨與內文規則、執行與測試流程、群組名單以及常見問題排查。

---

# 部門出勤報表自動寄送工具（README）

本工具透過批次檔（`.bat`）設定環境變數並呼叫獨立的 PowerShell 腳本（`.ps1`），自動掃描指定資料夾中的出勤報表，依檔名後綴對應部門與收件人，透過 MailCloud SMTP（Port 25、`STARTTLS`、`AUTH LOGIN`）寄出含附件的信件，並在寄送成功後將報表搬移至 `Sent` 資料夾歸檔。

## 目錄結構與檔案說明

建議將主程式與啟動檔放在同一個資料夾（例如 `C:\Users\chuanhsu\Desktop\Send\`）：

* `Run-Attendance.bat`：主要啟動入口，負責設定報表路徑、寄件帳號、群組名單與各部門收件人變數，並呼叫 PowerShell 腳本。
* `Send-Attendance.ps1`：核心執行腳本，負責密碼安全輸入、TCP/SSL（`STARTTLS`）交握、Base64 編碼、動態組裝主旨與內文、附加檔案、寄送與搬移至 `Sent`。
* `export\`（報表來源資料夾）：存放待寄出的出勤報表（如 `202611_all.xls`、`202611_RD1.xls`、`202611_Sales.xls` 等）。
* `export\Sent\`（已寄出歸檔資料夾）：寄送成功的報表會自動移至此處（若不存在會自動建立）。

## 編碼與執行前提

* **存檔編碼**：`Send-Attendance.ps1` 含有繁體中文與正則表示式，**務必以「UTF-8 with BOM」存檔**，避免 Windows PowerShell 5.1 誤判編碼導致語法解析錯誤或中文字元截斷。
* **SMTP 連線**：連線至 `ms.mailcloud.com.tw` Port `25`，於 `EHLO` 後執行 `STARTTLS` 升級加密連線，再以 `AUTH LOGIN` 驗證 `chuanhsu@neotec.com.tw` 帳號與密碼。
* **互動式密碼輸入**：執行時會提示輸入信箱密碼（以 `SecureString` 讀取並在記憶體用畢後清除，不會寫死在腳本中）。

## 收件人與群組設定

在 `Run-Attendance.bat` 中可設定單一信箱或以**逗號 `,**` 分隔的多位收件人，亦可先定義群組變數再指派給部門變數。

### 群組帳號範例（`ManagerGroup`）

* `williamho@wyer.com.tw`
* `williamho@neotec.com.tw`
* `lcho@neotec.com.tw`
* `irischiang@neotec.com.tw`
* `yeatsyang@neotec.com.tw`



設定寫法範例：

```bat
set "GRP_MANAGER=williamho@wyer.com.tw,williamho@neotec.com.tw,lcho@neotec.com.tw,irischiang@neotec.com.tw,yeatsyang@neotec.com.tw"
set "TO_ALL=%GRP_MANAGER%"

```

### 部門後綴對應表

腳本會依據檔名（不含副檔名）結尾的後綴比對部門：

| 檔名後綴 | 預設部門顯示（`Dept`） | 預設稱謂（`Role`） | 對應批次檔變數 |
| --- | --- | --- | --- |
| `_RD1` | RD1部門 | RD Manager | `TO_RD1` |
| `_RD2` | RD2部門 | RD Manager | `TO_RD2` |
| `_ENG` | 工程部 | Engineering Manager | `TO_ENG` |
| `_Marketing` | 行銷部 | Marketing Manager | `TO_MARKETING` |
| `_QA` | 品保部 | QA Manager | `TO_QA` |
| `_Sales` | 業務部 | Sales Manager | `TO_SALES` |
| `_all` | 全公司 | Managers | `TO_ALL` |

若某部門的收件人變數留空，執行時會顯示警告並略過該部門檔案，不會中斷其他檔案的寄送。

## 動態主旨與內文規則

* **年月擷取**：優先從檔名開頭擷取 6 碼年月 `YYYYMM`（例如 `202611_all.xls` 擷取為年 `2026`、月 `11`、月份數值 `11`）；若檔名開頭不符合 `YYYYMM`，則自動改用當下系統年月。
* **主旨格式**：`{YYYY}-{MM}月{Dept}出勤報表`
* 範例：`2026-11月全公司出勤報表`




* **內文格式**：
```text
Dear {Role},

附件為{Dept}{M}月出勤報表, 請再查核TKS!

```


* 範例：
```text
Dear Managers,

附件為全公司11月出勤報表, 請再查核TKS!
```[cite: 4]


```





## 測試與正式上線建議流程

1. **測試階段**：將各部門 `TO_*` 暫時設為測試信箱（例如 `neo_mis@neotec.com.tw`），放入測試報表執行 `Run-Attendance.bat`。
2. **收信查核**：確認收到的信件主旨、內文、附件檔名與檔案大小皆正常，且報表已移至 `export\Sent\`。
3. **正式上線**：將各部門 `TO_*` 改為正式主管或群組信箱，並將測試報表清理或移回待測狀態後正式啟用。

## 常見問題排查

* **卡在「等待伺服器接受信件 (250)...」或逾時**：確認 `DATA` 結尾為完整的 `\r\n.\r\n`，並可視伺服器掃描附件的速度適度調整 `ReadTimeout` / `WriteTimeout`（目前為 `90000` 毫秒）。
* **主旨出現 `=?UTF-8?B?=` 或附件變成 `.dat**`：檢查 `Send-Attendance.ps1` 是否以 **UTF-8 with BOM** 儲存，且 `$mimeSubject` 與 `$mimeFileName` 皆透過 `'=?UTF-8?B?' + ... + '?='` 正確串接 Base64 編碼字串。


* **寄出後想收回信件**：可於 Mail2000 / MailCloud 網頁介面依 **個人設定 > 信件處理 > 信件回收** 查詢並回收（僅限同網域信件，外部網域如 `wyer.com.tw` 無法回收）。

---

你可以直接把這段內容存成 `README.md` 放進腳本資料夾；如果之後有新增部門後綴或接上工作排程，再補進對應段落即可。