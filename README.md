# Docx Macro Repair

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

Vào trang **[Releases](../../releases/latest)** và tải `Docx-Macro-Repair.exe` — chạy trực tiếp,
không cần cài Python.

Link cố định, luôn trỏ bản mới nhất (dùng để gửi cho người khác):

```
https://github.com/<owner>/<repo>/releases/latest/download/Docx-Macro-Repair.exe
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
| `.doc` nhị phân (OLE/CFB) | convert qua Word COM với `AutomationSecurity = 3` (macro bị disable tuyệt đối) |
| `.docx` đã sạch | không đụng tới |
| `.rtf`, `.dotx`, `.dotm`, `.pdf`, `.xlsx`… | **bỏ qua hoàn toàn** (kể cả khi truyền trực tiếp 1 file) |
| file 1,5 KB chỉ có `drs/` (stub không có `word/document.xml`) | báo `FILE RỖNG, không sửa` |

Mặc định: **quét cả folder con**, **không tạo thư mục sao lưu**, ghi đè tại chỗ (atomic).

## Dùng

**GUI** — nháy đúp EXE (không hiện cửa sổ console đen):

```
Folder: [....\Hồ sơ  công ty]                          [ Chọn... ]
[ ] Sao lưu bản gốc (_quarantine_docx)
┌──────────────────────────────────────────────────────────────┐
│ log realtime                                                 │
└──────────────────────────────────────────────────────────────┘
sẵn sàng                                        [ Thoát ] [ Chạy ]
```

**CLI**:

```powershell
# quét đệ quy 1 folder, sửa tại chỗ
.\Docx-Macro-Repair.exe "D:\Hồ sơ  công ty\Kế hoạch  2026"

# sao lưu bản gốc vào <folder>\_quarantine_docx trước khi sửa
.\Docx-Macro-Repair.exe "D:\A" --backup

# chỉ folder hiện tại, không đệ quy
.\Docx-Macro-Repair.exe "D:\A" --no-recursive

# không convert .doc nhị phân (chỉ xử lý package OOXML)
.\Docx-Macro-Repair.exe "D:\A" --no-word

# xem trước, không ghi
.\Docx-Macro-Repair.exe "D:\A" --dry-run

# chẩn đoán 1 file, in cấu trúc package, không sửa
.\Docx-Macro-Repair.exe --inspect "D:\A\file.docx"
```

Exit code `0` khi không có file lỗi, `1` khi có file lỗi.

> EXE là app GUI nên PowerShell **không chờ** nó xong: `& .\Docx-Macro-Repair.exe "D:\A"` trả về
> prompt ngay. Muốn chờ: `& .\Docx-Macro-Repair.exe "D:\A" | Out-Host` hoặc
> `Start-Process -Wait -NoNewWindow ".\Docx-Macro-Repair.exe" -ArgumentList '"D:\A"'`.
> Trong cmd: `start /wait "" "Docx-Macro-Repair.exe" "D:\A"`.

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
inline, xoá sẽ làm Word báo unreadable content) — tool chỉ in cảnh báo.

Sau khi ghi: mở lại zip, kiểm tra CRC từng entry, parse mọi `.xml`/`.rels`, xác nhận main content-type
và không còn part thực thi. Ghi ra file tạm cùng thư mục rồi `os.replace` → không bao giờ để lại file dở.
Chạy lại lần 2 không ghi gì (idempotent). Hỗ trợ Unicode/tiếng Việt nhiều khoảng cách và path > 260 ký tự.

## Giới hạn

- `.doc` nhị phân cần Word cài trên máy; không có Word thì báo lỗi rõ, không sửa bừa.
- File `.xlsx` (không có macro) bỏ qua; chỉ xử lý `.xlsm`.
- File mã hoá bằng mật khẩu: không xử lý (báo rõ), phải mở bằng Word rồi Save As.
- File stub chỉ có `drs/e2oDoc.xml` + `drs/downrev.xml`: **không có `word/document.xml`, không có text**
  → không có gì để phục hồi, phải xin lại file gốc từ người gửi.
- Nếu file đã từng được mở trước khi sửa, macro có thể đã chạy. Tool không diệt malware trên máy —
  chỉ làm sạch file.
- `.docx` đang mở trong Word sẽ báo `PermissionError`, không ghi đè.

## Repo có gì

```
docx_macro_repair.py            # toàn bộ tool: CLI + GUI + logic sửa package
assets/app.ico                  # icon EXE
.github/workflows/release.yml   # CI: build + smoke test + phát hành release
.gitignore
README.md
```

Không có file văn phòng mẫu, không có binary build trong repo (`.gitignore` chặn `*.docx`, `*.docm`,
`*.doc`, `*.exe`, `build/`).

## Build

Local (Windows, Python 3.14+):

```powershell
python -m pip install -U nuitka zstandard olefile
python -m nuitka --standalone --onefile --zig --enable-plugin=tk-inter `
  --windows-console-mode=attach --windows-icon-from-ico=assets/app.ico `
  --windows-company-name=BINH --windows-product-name="Docx Macro Repair" `
  --windows-file-version=1.3.0.0 --windows-product-version=1.3.0.0 `
  --windows-file-description="Docx Macro Repair - docm/doc to docx converter" `
  --include-package=olefile `
  --include-windows-runtime-dlls=no --assume-yes-for-downloads `
  --output-filename="Docx-Macro-Repair.exe" --output-dir=build docx_macro_repair.py
```

`--windows-console-mode=attach`: nháy đúp không hiện cửa sổ console đen, gọi từ terminal vẫn in log.

## CI/CD

Push lên `main` là workflow tự chạy:

1. đọc `APP_VERSION` trong `docx_macro_repair.py`;
2. smoke test trên source: dựng file docm-đổi-đuôi giả, sửa, kiểm tra không còn part thực thi,
   chạy lần 2 phải idempotent;
3. build EXE onefile bằng Nuitka + zig;
4. kiểm tra metadata và PE subsystem = 2 (GUI);
5. xoá release cũ của cùng version rồi tạo lại, đính `Docx-Macro-Repair.exe`, đặt `make_latest`.

Muốn ra bản mới: sửa `APP_VERSION` trong `docx_macro_repair.py` rồi commit lên `main`.
Nếu không đổi version, release hiện tại chỉ bị thay file EXE bằng bản mới nhất.

## Kiểm chứng đã chạy

- Bộ file thật: `.docx` nhiễm (808.075 B) → 26.986 B, mở lại bằng Word: `HasVBProject=False`,
  5 trang / 1684 từ / 4 bảng; `.doc` nhị phân giữ nguyên 25 trang / 10750 từ / 8 bảng;
  `.docm` và `.doc` giả OOXML đều ra `.docx` sạch.
- `.dotx` không bị chạm; không tạo `_quarantine_docx` khi không bật `--backup`.
- File stub: hash không đổi sau khi chạy.
- Chạy lần 2 trên cùng folder: không file nào bị ghi lại.
- `.xlsm` thật (có VBA thật) bị m0yv: sau sửa vẫn là `.xlsm`, còn `xl/vbaProject.bin` với module thật, payload/code m0yv bị bỏ; mở Excel chạy thử macro thật cho kết quả đúng.
- `.docm` có VBA thật + m0yv: giữ đuôi `.docm` và VBA thật, chỉ bỏ payload/code m0yv (kể cả block chèn ở cuối module); `.docm` có VBA thật nhưng không có m0yv được giữ nguyên.
- VBA module stream hoặc `vbaProject.bin` có byte lạ nối phía sau: dựng lại CFB/stream để bỏ phần dư.
