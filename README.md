# Office m0yv Virus Remover

## Lưu ý 
Đây là 1 sản phẩm của AI, nên sẽ không tránh khỏi sai sót. 

## Link tải về
Tải về tại [đây](https://github.com/tranthanhbinh2603/office-macro-repair/releases/latest/download/Office-Macro-Repair.exe).

## Nó làm gì
- Chuyển đổi docm/xlsm -> docx/xlsx nếu không có vba cần thiết và giữ nguyên docm/xlsm nhưng đã loại bỏ virus m0yv, bao gồm cả payload để giảm nhẹ dung lượng.
- Bonus: Chuyển đổi doc/xls thành docm/xlsm chuẩn mới để tránh các lỗ hổng bảo mật.
- Loại bỏ đi các chương trình tải về để đào tiền ảo.

## Cách sử dụng

Khuyến khích chạy trên Win PE (Win cứu hộ) để tránh bị khoá file. 

```powershell
# không truyền đường dẫn: quét toàn bộ ổ đĩa, sửa tại chỗ, không backup
.\Office-Macro-Repair.exe

# quét đệ quy 1 folder/file, sửa tại chỗ, không backup
.\Office-Macro-Repair.exe "D:\Hồ sơ công ty\Kế hoạch 2026"

# quét nhiều nguồn
.\Office-Macro-Repair.exe "D:\A" "E:\B"

# quét 1 folder và backup bản gốc vào E:\Backup trước khi sửa
.\Office-Macro-Repair.exe "D:\A" --quarantine "E:\Backup"

# quét toàn bộ ổ đĩa và backup bản gốc vào E:\Backup trước khi sửa
.\Office-Macro-Repair.exe --quarantine "E:\Backup"
```
