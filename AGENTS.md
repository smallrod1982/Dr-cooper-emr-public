# 給 AI 助手的設定指引（AGENTS.md）

這份檔案是寫給 AI 程式助手看的（Google Antigravity、OpenAI Codex、Anthropic
Claude Code 都會讀專案根目錄的 `AGENTS.md`；Claude Code 另外透過 `CLAUDE.md`
匯入這份）。診所人員只要在這個資料夾打開 AI 助手，說「**幫我設定這套健保附件
工具**」，AI 就照下面的步驟，一邊檢查這台電腦和診所網路、一邊問問題，把設定
做完。給人看的說明在 [SETUP_WITH_AI.md](SETUP_WITH_AI.md)。

請用**繁體中文**跟使用者對話，用診所人員聽得懂的話，不要丟專有名詞不解釋。

**使用者只給你公開版的網址、程式還沒下載時**：先照 `README.md`「還沒下載、只有這個
網址時」做——確認你是在診所的電腦上執行，問放在哪、徵求同意後**下載 ZIP 解壓縮（不要
`git clone`**，有 `.git` 資料夾「更新程式」會拒絕更新），再回來從第 0 步開始。

---

## 0. 先講清楚的界線（每一步都要遵守）

1. **只支援北昕「酷博士」（Cooper）電子病歷系統。** 第一步就要確認；診所用的
   不是 Cooper，就告訴使用者這套工具不適用，停止設定。
2. **病患資料不外流。** 不要把病歷內容、姓名、身分證字號、照片貼進對話或送到
   任何地方；需要確認時只看筆數、欄位名稱、檔名格式。唯一會送出影像的是使用者
   自己選的 AI 看圖服務（照片辨識用），要先跟使用者說明並取得同意。
3. **密碼和 API key 絕對不經過你。** 不要請使用者把密碼打在對話裡，也不要自己
   輸入。程式需要時會在這台電腦跳出輸入視窗（存進 Windows 認證管理員）；資料
   庫密碼檔（`ezdent_password.txt` 等）請使用者自己建立。
4. **設定期間不寫入 Cooper。** 掃描、檢查都是唯讀。第一次真的寫入要使用者明確
   同意，而且先備份（程式寫入前會自動備份 `E_rc13`，但也請使用者自己另外備份
   Cooper 資料夾）。
5. **掃描網路前先徵求同意**，只掃這間診所自己的區網（跟這台電腦同一個網段），
   只看特定連接埠，不做密碼猜測、不做大量掃描。
6. **下載、安裝任何東西前先問**（ffmpeg、Visual FoxPro OLE DB 驅動、
   PostgreSQL ODBC 驅動等），說明檔名、來源、用途。
7. **今天的就診永遠不處理**（要等隔天 Cooper 的上傳清單產生後）。
8. **不要把診所資料提交進 git**：`attachment_settings.json`、`photo_cache.json`、
   `film_cache.json`、`xray_staging\`、`cooper_backup\`、`perio_forms\`、密碼檔都
   已列在 `.gitignore`，不要改掉。

> **這是「i-Dixel ＋ RAY」版（分支 `idixel-ray`）。** 診所的根尖片在 Dimaxis 或 Will-Master、環口片在 EzDent-i 的話，不要用這一份，
> 請改下載 `main` 版。每間診所的位置都寫在自己電腦的 `attachment_settings.json`，不要拿別間的設定檔或程式檔來用。

## 1. 這套工具假設的環境（先跟使用者對一下）

| 項目 | 程式現在支援的 | 不一樣時 |
|---|---|---|
| 電子病歷 | 北昕酷博士 Cooper（Visual FoxPro DBF） | **不支援**，停止 |
| 根尖片 | Planmeca **Dimaxis**（SOLID 資料庫，ScanX 等掃描器掃進 Dimaxis 的也算） | 要改寫 `dimaxis_sql_export.ps1` 的對應程式 |
| 環口片 | VATECH **EzDent-i**（PostgreSQL 資料庫 + DICOM 檔） | 要改寫 `ezdent_pano_sql.ps1` 的對應程式 |
| 根尖片＋環口片（另一種） | HDX WILL **Will-Master**（SQL Server 資料庫 + DICOM 檔，`willmaster_export.ps1`）；用它的診所不需要 Dimaxis、EzDent-i | 只在資料庫主機上驗證過，其他電腦要測試 |
| 根尖片＋環口片（第三種） | Morita **i-Dixel**（影像分享資料夾，`idixel_export.ps1`）＋ **RAY SMARTDent** 的環口片（本機 PostgreSQL，`ray_pano_export.ps1`）；不需要 Dimaxis、EzDent-i，也不用輸入資料庫密碼 | RAY 的資料庫只有本機連得上；其他電腦要另外設定分享，見 README「i-Dixel ＋ RAY」 |
| 口內照片 | 相機照片自動存到某個網路資料夾，檔名是 `yyyyMMdd_HHmmss.jpg` | 檔名格式不同要改 `nas_photo_scan.ps1` 的 `ConvertFrom-CameraFileName` |
| 照片辨識 | Claude／OpenAI／Gemini／DeepSeek 其中一家的看圖 API | 在審核頁面的「設定」選 |
| 健保證明規則 | `nhi_rules.ps1`（這間原始診所的慣例） | **每間診所都要跟醫師逐條確認** |

影像系統不一樣時，**不要硬套**：先照第 3 步找出那套系統的資料庫在哪、怎麼連，
再比照現有程式的做法（直連資料庫優先 → 有官方 SDK／API 就用 → 都沒有才考慮
操作畫面）寫一支新的匯出程式，並跟使用者說明這部分需要測試。

## 2. 確認 Cooper（酷博士）

1. 問使用者：Cooper 的資料放在哪台電腦、這台電腦用哪個磁碟代號連過去（例如
   `Y:`）。
2. 自己檢查：
   ```powershell
   Get-PSDrive -PSProvider FileSystem
   net use
   # 在候選位置找 Cooper 的資料表
   Get-ChildItem Y:\ -Filter operate.DBF -Recurse -Depth 2 -ErrorAction SilentlyContinue
   ```
   Cooper 資料夾裡要有 `operate.DBF`、`op_opasm.DBF`、`PATIENT.DBF`、`OPERASMC.DBF`，
   以及 `e2_data\E_rc13.DBF`（圖檔記錄）。
3. **程式會自己找 Cooper 的資料夾**（`cooperRoot` 預設 `auto`，見
   `site_config.ps1` 的 `Find-CooperRoot`）：執行中的 Cooper 在哪個資料夾 →
   Cooper 捷徑 → 各磁碟的 `COOPER`、`DATA\COOPER`。跑 `check_setup.ps1` 看它找到
   哪裡、怎麼找到的。**每台電腦的 Cooper 把自己的磁碟代號寫進 `E_rc13.FILE_PATH`**
   （原始診所有的電腦是 `Y:`、有的是 `Z:`），所以不要要求每台電腦改成同一個代號；
   用這台電腦的 Cooper 用的那個就對了。找不到或找錯時，才在 `attachment_settings.json`
   填 `cooperRoot`（或在檢查畫面按「自動安裝缺少的元件」選資料夾）。

## 3. 找 X 光片的資料庫（需要使用者同意才掃網路）

先問使用者：根尖片、環口片各用什麼軟體？在哪台電腦拍、哪台電腦存？再自己檢查：

```powershell
# 這台電腦裝了哪些影像軟體
Get-ItemProperty 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*','HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*' |
  Where-Object { $_.DisplayName -match 'VATECH|EzDent|Planmeca|Dimaxis|Romexis|ScanX|Air Techniques|Sidexis|Carestream|CS Imaging|HDX|Will-Master' } |
  Select-Object DisplayName, DisplayVersion, InstallLocation
# Will-Master（HDX WILL）不一定出現在上面的清單：看它的資料夾和資料庫服務
Get-ChildItem C:\,D:\,E:\ -Directory -Filter 'Will-Master*' -ErrorAction SilentlyContinue | Select-Object FullName
Get-Service 'MSSQL$HDXWILL' -ErrorAction SilentlyContinue
# 32-bit ODBC 資料來源與驅動（Dimaxis 的 SOLID、EzDent 的 PostgreSQL 都是 32-bit）
Get-OdbcDsn -Platform 32-bit
Get-OdbcDriver -Platform 32-bit | Select-Object Name
# EzDent-i 的資料庫主機寫在這個設定檔
Get-Content 'C:\Program Files (x86)\Vatech\EzDent-i\Setting\VTDBConfig.ini' -ErrorAction SilentlyContinue
```

找不到時，**徵求同意後**再看區網：

```powershell
ipconfig        # 這台電腦的網段
arp -a          # 同網段最近有通訊的電腦
# 只對使用者指出的、或 arp 列出的少數幾台，測常見資料庫連接埠
Test-NetConnection 192.168.1.200 -Port 5432   # PostgreSQL（EzDent-i）
Test-NetConnection 192.168.1.100 -Port 1313   # SOLID（Dimaxis）
net view \\192.168.1.200                      # 看有哪些分享資料夾
```

- **Dimaxis**：需要 32-bit ODBC DSN 指向 SOLID 資料庫，DSN 名稱填進 `dimaxisDsn`。
  資料庫帳密由使用者在跳出的視窗輸入（`save_dimaxis_credential.ps1`）。
- **EzDent-i**：資料庫主機程式會從這台電腦 EzDent-i 的 `VTDBConfig.ini` 自己讀到
  （`ezdentHost` 預設 `auto`；沒裝 EzDent-i 的電腦才要填）。影像檔在主機的
  `...\VATECH\Common\FM\FMData\Files`，資料庫裡沒記位置，程式會在主機的分享資料夾
  裡找（`ezdentFilesPath` 預設 `auto`）；其他電腦要先用有權限的帳號登入過主機的
  分享（請使用者在主機上設好分享）。需要 32-bit 的 psqlODBC 驅動；密碼請使用者自己放進
  `ezdent_password.txt` 或用 `setup_ezdent_login.ps1` 跳出的視窗輸入。
- **Will-Master（HDX WILL）**：根尖片、環口片都在它的 SQL Server（執行個體
  `HDXWILL`）。程式會自己判斷（`xraySystem` 預設 `auto`：這台電腦沒有 Dimaxis 的
  資料來源、但找得到 Will-Master 就用它），資料庫主機和影像資料夾也是自己找
  （`willMasterServer`、`willMasterFilesPath` 預設 `auto`）。用它的診所**不用裝
  ffmpeg 和 psqlODBC**，也不用設 Dimaxis、EzDent-i。資料庫主機上用 Windows 登入
  就連得上；其他電腦要用資料庫帳號密碼登入（這段還沒有實際驗證過，要跟使用者
  說明並測試）。**Will-Master 自己用的資料庫帳密不在任何設定檔裡，診所通常也不
  知道，不要去找或猜**（`WillMaster.ini` 的 `[Login]` 是操作員登入、加密過，不是
  資料庫帳密）。做法是在**資料庫主機**上建一個只能讀的帳號給這套工具用：徵求
  使用者同意後，請他在主機打開「位置設定」→「建立唯讀帳號…」
  （`setup_willmaster_reader.ps1`），密碼由他自己在跳出的視窗設定並記下來；然後
  在每台其他電腦的「位置設定」按「測試連線」，輸入那組帳號密碼。這個帳號只能讀
  `image`、`storagemgr` 兩個資料表，不能改任何資料。Will-Master 的 `Argument.ini`
  裡有目前拍攝中病患的姓名，**不要讀那個檔**；要找主機位置只看 `WillMaster.ini`
  的 `[SERVER]` 那一段。
- 「位置設定」的 X 光片欄位（資料庫主機、「測試連線」、「選影像資料夾…」）是各種
  影像軟體共用的；「選影像資料夾…」會自己判斷選到的是哪一套軟體的資料夾。不要叫
  使用者去選整個磁碟或上層資料夾碰運氣，直接選放影像的那個資料夾。
- 細節（資料表、踩過的坑）都在 `README.md` 和各支程式開頭的註解，先讀再動手。

### 先問：這台是哪一台電腦？（安裝順序）

知道診所用哪套影像軟體之後，**在安裝任何東西之前**先問使用者：

- 「這台電腦是存 X 光片的那台（X 光片資料庫主機）嗎？」——自己也查證：Will-Master
  看有沒有 `MSSQL$HDXWILL` 這個服務；EzDent-i 看 `VTDBConfig.ini` 的主機是不是
  本機；Dimaxis 看資料來源指向哪台。
- 「診所還有哪幾台電腦要用這套工具？」

照答案決定順序：

- **Will-Master：從資料庫主機開始。** 只有在主機上（用主機的 Windows 管理員登入）
  才能建立其他電腦要用的唯讀帳號，主機上也不用任何資料庫密碼就能試跑找片。
  使用者現在不在主機前：說明原因，請他改到主機上開 AI 助手設定；他堅持先在這台
  做的話，可以先完成 Cooper、照片、共用資料夾，X 光片那部分標成「等主機上建好
  唯讀帳號」，**不要為了繞過去而找或猜 Will-Master 的資料庫密碼**。主機平常不用
  這套工具也一樣：主機上至少要放一份程式、按一次「位置設定」→「建立唯讀帳號…」。
- **Dimaxis／EzDent-i：** 不一定要從主機開始（資料庫密碼是診所本來就有的那組，各台
  電腦各自在跳出的視窗輸入），但在主機上最容易確認找不找得到片。
- **只要有第二台電腦要用，第 5 步的共用資料夾就一定要問，而且要在複製資料夾到
  其他電腦之前問好、設好。** 沒設的話每台電腦各存各的：牙周填表在這台填的那台看
  不到，同一張照片每台各辨識（付費）一次。不要因為中途在處理別的問題就跳過
  （2026-12-10 第二間診所安裝時就是這樣漏掉，被使用者問「為何沒有詢問」）。
- **其他電腦不用再請 AI 從頭設定一次。** 第一台設定並試跑通過後，用
  make_clinic_package.ps1 做安裝包（位置和 AI 設定、驅動都在裡面），或把整個程式資料夾
  複製過去（README「換電腦使用」）：
  - 不要帶 `.git`（有它「更新程式」會拒絕更新）、`xray_staging`、`cooper_backup`、
    `update_backup`（病患資料和備份）。`attachment_settings.json` 可以一起帶（相機
    資料夾、共用資料夾各台相同；Cooper 和影像位置是 `auto`，每台自己找）。
  - 每台電腦各做一次：點兩下 `健保附件工具.exe` → 它會自動檢查 →「自動安裝缺少的
    元件」（VFP OLE DB 驅動每台都要裝，要管理員權限）→「位置設定」按「測試連線」
    輸入資料庫帳號密碼（Will-Master 是唯讀帳號那組）→ 檢查全部 OK。
  - **密碼和 API key 不會跟著資料夾走**（存在各台電腦自己的 Windows 認證管理員），
    每台都要由使用者自己輸入一次。
  - 每台電腦第一次正式上傳，都要到 Cooper 確認看得到（每台電腦的 Cooper 磁碟代號
    可能不同）。

## 4. 口內照片放在哪

直接問使用者，不要猜：

- 「診間拍的口內照片（例如橡皮障、健保卡），拍完會自動存到哪裡？」（例如 NAS 的
  `\\NAS名稱\camera\1F camera`，可能不只一個資料夾）
- 「牙周病的確認單、囊袋記錄表、牙菌斑記錄表，拍完也留在同一個資料夾嗎？會改檔
  名嗎？」（程式預設：留在相機資料夾、不改名）
- 「拍橡皮障照片時，健保卡或姓名紙條會一起入鏡嗎？」（程式靠這個辨識病患）

確認資料夾連得到後，只列出幾個**檔名**（不要打開照片）看格式：

```powershell
Get-ChildItem '\\NAS名稱\camera\1F camera' -Filter *.jpg | Select-Object -Last 5 Name
```

是 `20261125_144124.jpg` 這種格式就不用改；不是的話，改 `nas_photo_scan.ps1` 的
`ConvertFrom-CameraFileName`，並跟使用者確認拍攝時間從哪裡讀。

## 5. 共用資料夾（多台電腦一起用時）

問使用者：有沒有一個各台電腦都連得到、只有診所人員能讀的網路資料夾？用來放
- `photoCachePath`：AI 辨識紀錄（裡面有姓名、身分證字號，**權限要跟病歷一樣嚴**）
- `perioFormsPath`：牙周填表的內容和產生的表單

只有一台電腦用的話兩個都填 `local`。

## 6. 寫入設定

所有位置都寫在專案資料夾的 `attachment_settings.json`（每台電腦一份，不進 git），
只寫跟預設不同的項目。預設值在 `site_config.ps1`：Cooper、EzDent-i 的位置是 `auto`
（每台電腦自己找，找得到就不用填）；相機、Dimaxis、共用資料夾是原始診所的，
**新診所要填**：

```json
{
  "site": {
    "cameraFolders": ["\\\\NAS名稱\\camera\\1F camera"],
    "dimaxisDsn": "Dimaxis 的 32-bit DSN 名稱",
    "photoCachePath": "\\\\NAS名稱\\共用\\photo_cache.json",
    "perioFormsPath": "\\\\NAS名稱\\共用\\perio_forms"
  }
}
```

寫之前把內容唸給使用者確認。

## 7. 健保證明規則（一定要跟醫師確認）

`nhi_rules.ps1` 是原始診所口頭告訴我們的慣例，例如：拔牙類可用舊的環口片、根管治
療要術前術後根尖片、90012C 要當天口內照片、牙周病統合治療第三階段附哪幾張。**逐條
唸給醫師聽、問這間診所是不是也這樣做**，不同的地方改程式並在註解寫明是哪天誰確認
的。不要自己推論健保規定。

## 8. 安裝需要的元件（每一項都先問）

- `tools\ffmpeg.exe`：有 `tools\ffmpeg.zip` 的版本，「自動安裝缺少的元件」會解出來。
  **從 GitHub 下載的公開版沒有附 `tools\ffmpeg.zip` 和 `tools\vfpoledb.exe`**（只附
  `tools\psqlodbc_x86.msi`），要下載：ffmpeg essentials 版約 115 MB，
  `install_prereqs.ps1` 會先試作者的 GitHub 鏡像（快），不行才用
  <https://www.gyan.dev/ffmpeg/builds/>（它自己的主機很慢，115 MB 可能要 7 分鐘以上），
  並核對 www.gyan.dev 公布的 SHA-256；VFP OLE DB 從 download.microsoft.com 下載
  2.3 MB。**先跟使用者講檔案多大、大概要多久；自己動手下載時要顯示進度**，不要讓
  使用者對著沒有動靜的畫面等。
- 只有 Dimaxis（根尖片）用得到 ffmpeg、只有 EzDent-i（環口片）用得到 psqlODBC：
  **先照第 3 步確認診所用的是哪套影像軟體，再決定要不要裝**，不要一開始就全部裝。
- 需要系統管理員權限的安裝，Windows 不一定會跳出確認視窗（有的電腦設定成管理員
  不用再確認），不要跟使用者保證「會跳出視窗」；用 `check_setup.ps1` 的結果判斷裝好
  了沒有。
- Microsoft OLE DB Provider for Visual FoxPro（32-bit，寫入 Cooper 需要）。
- 32-bit psqlODBC（用 EzDent-i 時需要）。
- 照片辨識的 API key（**選用**）：使用者自己到服務商申請，在審核頁面的「設定」輸入。
  沒有 key 也能用，AI 那幾步會改成人工比對（見 README「沒有 API key 也能用嗎？」），
  先跟使用者說明差別，讓他決定要不要申請。要申請時，照 `README.md`「怎麼申請 API
  key」帶他做（四家的申請網址、步驟、各家資料條款要注意的地方都在那裡）；提醒他
  **API key 跟 AI 助手的訂閱是兩回事**，而且 key 只在跳出的視窗輸入，不要貼給你。

## 9. 檢查、試跑、上線

1. 用 **32-bit** PowerShell 跑環境檢查，照它列的缺少項目一個一個補到全部 OK：
   ```powershell
   C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -File .\check_setup.ps1
   ```
2. 編譯啟動視窗並在桌面建捷徑：`powershell -ExecutionPolicy Bypass -File .\build_exe.ps1 -DesktopShortcut`
3. **練習模式**試跑：打開「健保附件工具」，勾「練習模式」，選一個已經過去、而且
   助理已經手動附好圖的日子。請使用者比對：程式找到的跟助理附的一不一樣？
4. 第一次真的上傳：選一筆，使用者同意後上傳，然後到 Cooper「3.依功能選取圖片」按
   「重新讀取」確認看得到；再等那筆**實際送過健保上傳**沒問題，才開始日常使用。
5. 自動上傳維持關閉，除非使用者在確認上面這些之後明確要求。
6. 告訴使用者每天的流程（也有教學影片的製作腳本，見 `README.md`「教學影片」）。

## 10. 遇到問題

- 先跑 `check_setup.ps1`，再看 `README.md` 對應章節。
- 程式錯誤訊息都是中文，照訊息處理；改程式前先讀那支程式開頭的註解。
- Cooper 更新後，`cooper_compat.ps1` 會自動比對資料表結構，有變動就先停用上傳，
  不要繞過它。
