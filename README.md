# Office Macro Repair

## Đây là 1 sản phẩm của AI, nên sẽ không tránh khỏi sai sót. 

Công cụ Windows sửa và chuyển file Word về `.docx` sạch — dùng cho thư mục văn bản bị nhiễm
macro (docm đổi đuôi thành docx, hoặc tải về từ email) khiến Word báo
*"The file cannot be opened because there are problems with the contents"*.

Phần lớn file gặp lỗi này không hỏng nội dung: chúng chỉ bị **đổi đuôi từ `.docm` sang `.docx`**
mà phần thực thi (VBA, ribbon callback, payload nhúng) vẫn còn nằm trong file. Word thấy
`[Content_Types].xml` khai báo main part là `macroEnabled` nhưng đuôi file lại là `.docx` → từ chối mở.

Tool dựng lại đúng package đó thành `.docx`/`.xlsx` thật và bỏ phần thực thi, **giữ nguyên toàn bộ nội dung**.
Với file có VBA thật bị nhiễm m0yv (`.docm`/`.xlsm`), tool chỉ bỏ payload và code m0yv chèn vào
module, **giữ nguyên VBA thật và giữ nguyên đuôi `.docm`/`.xlsm`**.

## Tải về

Vào trang **[Releases](../../releases/latest)** và tải `Office-Macro-Repair.exe` — chạy bằng dòng lệnh
trong PowerShell/CMD, không cần cài Python; không có GUI, khi mở trực tiếp sẽ tự ẩn cửa sổ console.

Link cố định, luôn trỏ bản mới nhất (dùng để gửi cho người khác):

```
https://github.com/tranthanhbinh2603/office-macro-repair/releases/latest/download/Office-Macro-Repair.exe
```

## Nó xử lý những gì

| Gặp | Kết quả |
|---|---|
| `.docx` bị đổi đuôi từ `.docm` mà chưa gỡ sạch | dựng lại thành `.docx` sạch, **ghi đè tại chỗ, giữ nguyên tên file**; nếu có VBA thật + m0yv thì giữ VBA thật và đổi sang `.docm` |
| `.docm` chỉ chứa macro m0yv | dựng lại thành `.docx`, xoá file `.docm` gốc |
| `.docm` có VBA thật kèm m0yv | chỉ bỏ payload/code m0yv, **giữ VBA thật**, giữ đuôi `.docm` |
| `.docm` có VBA thật, không có dấu hiệu m0yv | giữ nguyên, không đụng tới |
| `.xlsm` có VBA thật kèm m0yv | chỉ bỏ payload/code m0yv, **giữ VBA thật**, giữ đuôi `.xlsm` |
| `.xlsm` chỉ có macro m0yv | bỏ toàn bộ macro, dựng lại thành `.xlsx`, xoá file `.xlsm` gốc |
| `.xlsm` không có dấu hiệu m0yv | giữ nguyên, không chuyển thành `.xlsx` |
| `.doc` mà thực chất là package OOXML (docm/docx đổi đuôi) | dựng lại thành `.docx`, xoá file `.doc` gốc |
| `.doc` nhị phân (OLE/CFB) | convert qua Word COM, nếu không có thì TextMaker COM (SoftMaker), cuối cùng fallback thuần Python `doc2docx`; macro bị disable tuyệt đối → `.docx`, xoá `.doc` gốc |
| `.xls` mà thực chất là package OOXML (xlsx/xlsm đổi đuôi) | dựng lại thành `.xlsx` (hoặc `.xlsm` nếu có VBA thật + m0yv), xoá file `.xls` gốc |
| `.xls` nhị phân (OLE/CFB) hoặc `.xls` định dạng cũ (XML/HTML/TSV) | convert qua Excel COM, nếu không có thì PlanMaker COM, cuối cùng fallback thuần Python `xlrd+openpyxl`; macro bị disable tuyệt đối → `.xlsx`, xoá `.xls` gốc |
| `.docx` đã sạch | không đụng tới |
| Word/Excel để lại file tạm kiểu `*.docx.tmp`, `*.docm.tmp`, `*.xlsm.tmp`, `*.doc.tmp`, `*.xls.tmp` (file tạm nhiễm m0yv của Word) | nhận diện theo đuôi kép, sửa/chuyển thành file Office sạch đúng tên (bỏ `.tmp`), xoá file tạm gốc; file `.tmp` lành được giữ nguyên và chỉ đếm `sạch` |
| Thư mục XMRig/miner `...\ProgramData\<16 hex>\<16 hex>\` (ID thay đổi theo lần cài) | tự động phát hiện theo cấu trúc thư mục/file, dừng tiến trình miner (kể cả `dllhost.exe` đã nạp DLL trong thư mục), xoá Run key/task/service/COM persistence, `takeown`/`icacls` mở khoá quyền, xoá toàn bộ thư mục; file còn khoá được chuyển sang xoá khi khởi động lại |
| File tạm m0yv trong `%APPDATA%`, `%LOCALAPPDATA%`, `%TEMP%` và AppData các user khác (ví dụ `<số>.tmp`) | nhận diện PE loader WinHTTP tải `installer.bin`/`installer.exe`, stage3 có chuỗi `MicrosoftEdgeUpdateRun`/`MicrosoftEdgeUpdateTaskMachine`, hoặc XMRig `stratum+tcp`/`_RANDOMX`; xoá kèm mở khoá quyền nếu bị chặn |
| `.rtf`, `.dotx`, `.dotm`, `.pdf`, `.xlsx`… | **bỏ qua hoàn toàn** (kể cả khi truyền trực tiếp 1 file) |
| file 1,5 KB chỉ có `drs/` (stub không có `word/document.xml`) | báo `FILE RỖNG, không sửa` |

Mặc định: **quét toàn bộ ổ đĩa cố định/removable nếu không truyền đường dẫn**, **luôn quét đệ quy**,
**không tạo thư mục sao lưu** (chỉ backup khi có `--quarantine DIR`), ghi đè tại chỗ (atomic),
luôn convert `.doc`/`.xls` nhị phân qua Word/Excel/TextMaker/PlanMaker nếu có, nếu không có thì fallback thuần Python (chạy được trong WinPE không cần Office lẫn PowerShell), và luôn in log.

File đã sạch (`.docx`, `.xlsm`, `.docm` lành…) chỉ được đếm vào `sạch N` ở dòng tổng kết, **không in từng dòng** để log gọn khi quét thư mục lớn.

**Tự chạy song song** (không cần thêm tuỳ chọn): từ 8 file trở lên khi CPU có từ 2 nhân, tool dùng tối đa 4 tiến trình con (`multiprocessing`, Windows spawn) để xử lý nhiều file cùng lúc; ít file hơn chạy tuần tự cho nhanh. `convert` COM (Word/Excel/TextMaker/PlanMaker) được tuần tự hóa bằng named mutex nên không giẫm nhau; nếu môi trường không spawn được tiến trình con thì tự quay về chạy tuần tự.

## Dùng

**CLI** (chỉ chạy bằng dòng lệnh):

```powershell
# không truyền đường dẫn: quét toàn bộ ổ đĩa, sửa tại chỗ, không backup
.\Office-Macro-Repair.exe

# quét đệ quy 1 folder/file, sửa tại chỗ, không backup
.\Office-Macro-Repair.exe "D:\Hồ sơ  công ty\Kế hoạch  2026"

# quét nhiều nguồn
.\Office-Macro-Repair.exe "D:\A" "E:\B"

# quét 1 folder và backup bản gốc vào E:\Backup trước khi sửa
.\Office-Macro-Repair.exe "D:\A" --quarantine "E:\Backup"

# quét toàn bộ ổ đĩa và backup bản gốc vào E:\Backup trước khi sửa
.\Office-Macro-Repair.exe --quarantine "E:\Backup"
```

Chỉ còn các tuỳ chọn: `PATH ...` (không bắt buộc), `--quarantine DIR`, `--version`, `-h/--help`.
Đã bỏ `--backup`, `--no-backup`, `--dry-run`, `--inspect`, `--no-recursive`, `--no-word`, `--quiet`:
luôn quét đệ quy, luôn convert `.doc`/`.xls` nhị phân (COM nếu có, fallback thuần Python nếu không), luôn in log, không có chế độ xem trước/chẩn đoán.

Exit code `0` khi không có file lỗi, `1` khi có file lỗi/không đọc được/convert thất bại, `2` khi sai tham số
hoặc không tìm thấy ổ đĩa. EXE là ứng dụng console nên PowerShell/CMD chờ chạy xong và trả exit code trực tiếp.

## Cơ chế sửa

Bỏ khỏi package (khi không có VBA thật hoặc chỉ bỏ phần m0yv):

- `word/vbaProject.bin`, `word/vbaData.xml` (hoặc `xl/vbaProject.bin` với `.xlsm`)
- `customUI/*` (ribbon `onLoad` gọi macro — với VBA thật chỉ bỏ customUI m0yv)
- `customXml/*` / `xl/customXml/*` chứa payload m0yv dạng `<tag>base64 rất lớn</tag>`
  (mẫu đã gặp: 1.032.395 B → 774.288 B shellcode/BMP); customXml hợp lệ khác được giữ
- `_xmlsignatures/*`, `word/webextensions/*`
- `w:attachedTemplate` trong `word/settings.xml`
- mọi relationship trỏ tới các part trên, và relationship/`Override` trỏ tới part **không còn tồn tại**
  (file bị gỡ dở bằng tay)

Với `.docm`/`.xlsm` có VBA thật bị chèn code m0yv (kể cả chèn vào cuối file):

- giải nén MS-OVBA từng module, bỏ block comment/khai báo API `VirtualAlloc`/`VirtualProtect`/
  `RtlMoveMemory`/`CreateThread`, hằng `MEM_COMMIT`/`PAGE_*`, `Sub <tên ngẫu nhiên>()` đọc
  `CustomXMLParts` + `MSXML2.DOMDocument` và các dòng gọi `<tên ngẫu nhiên>` được chèn vào
  procedure gốc;
- giữ nguyên code VBA thật còn lại; nếu module không còn code thật nào (project chỉ là m0yv)
  thì bỏ toàn bộ project như trường hợp không có VBA thật;
- nén lại module MS-OVBA, cập nhật `MODULEOFFSET` trong `VBA/dir`, dựng lại CFB
  `vbaProject.bin` (bỏ performance cache cũ và mọi byte lạ nối thêm sau CFB).

Sửa: main content-type trong `[Content_Types].xml` → `document.main+xml` (hoặc
`spreadsheetml.sheet.main+xml` cho `.xlsx`); với `.docm`/`.xlsm` giữ VBA thật thì giữ
`macroEnabled.main+xml`.

Giữ nguyên: `word/document.xml` **không đổi một byte nào** → text, bảng, style, ảnh, header/footer,
section, page setup y nguyên. `word/embeddings/*` và `word/activeX/*` cũng được giữ (được tham chiếu
inline, xoá sẽ làm Word báo unreadable content). Part nhúng Equation/MathType/PBrush và workbook
OOXML không macro được nhận diện là an toàn nên giữ nguyên im lặng; part nhúng lạ/ActiveX/có macro
mới in cảnh báo.

Sau khi ghi: mở lại zip, kiểm tra CRC từng entry, parse mọi `.xml`/`.rels`, xác nhận main content-type
và không còn part thực thi. Ghi ra file tạm cùng thư mục rồi `os.replace` → không bao giờ để lại file dở.
Chạy lại lần 2 không ghi gì (idempotent). Hỗ trợ Unicode/tiếng Việt nhiều khoảng cách và path > 260 ký tự.

## Giới hạn

- `.doc`/`.xls` nhị phân: **không bắt buộc cài Office** — tool ưu tiên Word/Excel COM nếu có, sau đó TextMaker/PlanMaker COM (SoftMaker), cuối cùng fallback thuần Python (`doc2docx` cho `.doc`, `xlrd+openpyxl` cho `.xls`). Không cần PowerShell.
  - Fallback `xlrd+openpyxl`: giữ giá trị ô, ngày/giờ, định dạng số, font/màu/viền/nền, merge, độ rộng cột/chiều cao dòng, nhiều sheet; **công thức chỉ còn giá trị đã tính**, không giữ chart/ảnh/conditional formatting/pivot/macro; file `.xls` mã hoá mật khẩu không đọc được. `.xls` thực chất là HTML/SpreadsheetML 2003/CSV/TSV cũng được chuyển sang `.xlsx` bằng parser thuần Python.
  - Fallback `doc2docx`: giữ văn bản, định dạng, bảng, ảnh, header/footer, list...; một số tính năng hiếm có thể bị lược bỏ và được ghi trong report nội bộ; không hỗ trợ file có mật khẩu.
- File `.xlsx` (không có macro) bỏ qua; chỉ xử lý `.xlsm`.
- File mã hoá bằng mật khẩu: không xử lý (báo rõ), phải mở bằng Word rồi Save As.
- File stub chỉ có `drs/e2oDoc.xml` + `drs/downrev.xml`: **không có `word/document.xml`, không có text**
  → không có gì để phục hồi, phải xin lại file gốc từ người gửi.
- Nếu file đã từng được mở trước khi sửa, macro có thể đã chạy. Tool không diệt malware trên máy —
  chỉ làm sạch file.
- `.docx` đang mở trong Word sẽ báo `PermissionError`, không ghi đè.

## Repo có gì

```
office_macro_repair.py         # toàn bộ tool: CLI + logic sửa package
assets/app.ico                  # icon EXE
.github/workflows/release.yml   # CI: build + smoke test + phát hành release
.gitignore
README.md
```

Không có file văn phòng mẫu, không có binary build trong repo (`.gitignore` chặn `*.docx`, `*.docm`,
`*.doc`, `*.exe`, `build/`).

## Kiểm tra source

Dự án dùng chung khung kiểm chứng (harness) với `mtb-expiros-cleaner`: sau mỗi lần sửa source,
chạy:

```powershell
uv run python verify_python.py
```

Harness tự dọn comment/docstring, format bằng ruff, chạy ruff lint, deep AST checks, pyright,
mypy và `py_compile`; kết quả phải là `Verification PASSED`. Cấu hình dependency/dev nằm trong
`pyproject.toml` + `uv.lock`; `verify_python.py` và `AGENT.md` đi kèm.

## Build

Local (Windows, Python 3.14+):

```powershell
python -m pip install -U nuitka zstandard olefile xlrd openpyxl msdoc2docx defusedxml
python -m nuitka --standalone --onefile --zig `
  --windows-console-mode=force --windows-icon-from-ico=assets/app.ico `
  --windows-company-name=BINH --windows-product-name="Office Macro Repair" `
  --windows-file-version=1.5.6.0 --windows-product-version=1.5.6.0 `
  --windows-file-description="Office Macro Repair - Word/Excel macro cleaner" `
  --include-package=olefile --include-package=doc2docx `
  --include-package=xlrd --include-package=openpyxl --include-package=et_xmlfile `
  --include-package=defusedxml `
  --include-windows-runtime-dlls=no --assume-yes-for-downloads `
  --output-filename="Office-Macro-Repair.exe" --output-dir=build office_macro_repair.py
```

`--windows-console-mode=force`: EXE là ứng dụng dòng lệnh — chạy trong PowerShell/CMD thì dùng đúng
console hiện có (đồng bộ, có log và exit code); nếu mở trực tiếp/double-click thì tool tự ẩn cửa sổ
console, không có GUI hay cửa sổ nào hiện ra.

## CI/CD

Push lên `main` là workflow tự chạy:

1. đọc `APP_VERSION` trong `office_macro_repair.py`;
2. smoke test trên source: dựng file docm-đổi-đuôi giả, sửa, kiểm tra không còn part thực thi,
   chạy lần 2 phải idempotent; kiểm tra `.xlsm` sạch giữ nguyên và `.xlsm` m0yv-only ra `.xlsx`;
3. build EXE onefile bằng Nuitka + zig (console, không tkinter);
4. kiểm tra metadata, PE subsystem = 3 (Console) và chạy thử `--version`;
5. xoá release cũ của cùng version rồi tạo lại, đính `Office-Macro-Repair.exe`, đặt `make_latest`.

Muốn ra bản mới: sửa `APP_VERSION` trong `office_macro_repair.py` rồi commit lên `main`.
Nếu không đổi version, release hiện tại chỉ bị thay file EXE bằng bản mới nhất.

## Kiểm chứng đã chạy

- Bộ file thật: `.docx` nhiễm (808.075 B) → 26.986 B, mở lại bằng Word: `HasVBProject=False`,
  5 trang / 1684 từ / 4 bảng; `.doc` nhị phân giữ nguyên 25 trang / 10750 từ / 8 bảng;
  `.docm` và `.doc` giả OOXML đều ra `.docx` sạch.
- `.dotx` không bị chạm; không tạo `_quarantine_docx` khi không bật backup.
- File stub: hash không đổi sau khi chạy.
- Chạy lần 2 trên cùng folder: không file nào bị ghi lại.
- `.xlsm` thật (có VBA thật) bị m0yv: sau sửa vẫn là `.xlsm`, còn `xl/vbaProject.bin` với module thật, payload/code m0yv bị bỏ; mở Excel chạy thử macro thật cho kết quả đúng.
- `.docm` có VBA thật + m0yv: giữ đuôi `.docm` và VBA thật, chỉ bỏ payload/code m0yv (kể cả block chèn ở cuối module); `.docm` có VBA thật nhưng không có m0yv được giữ nguyên.
- VBA module stream hoặc `vbaProject.bin` có byte lạ nối phía sau: dựng lại CFB/stream để bỏ phần dư.
