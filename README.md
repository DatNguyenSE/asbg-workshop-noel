# ASBG FPT - Workshop & Giao lưu Giáng sinh

Slide và kịch bản MC cho buổi workshop 22/12 của AWS Student Builder Group FPT.

- Link chiếu online: [điền link Vercel]
- Kịch bản MC: [kich-ban-mc-v2.md](kich-ban-mc-v2.md)

## Chiếu slide

Mở link Vercel (hoặc mở `slides/index.html` trên máy).

| Phím | Tác dụng |
|---|---|
| `F` | Bật/tắt toàn màn hình |
| `→`, `Space`, click chuột | Slide tiếp theo |
| `←` | Slide trước |
| `Home` / `End` | Slide đầu / cuối |

Muốn mở thẳng một slide thì thêm số vào cuối link, ví dụ `.../#10`.

Xuất PDF: `Ctrl+P` → Save as PDF → bật Background graphics.

## Sửa slide

Toàn bộ slide nằm trong một file: `slides/index.html`. Mỗi slide là một thẻ `<section class="slide">` và có comment đánh số phía trên, ví dụ `<!-- 8. Trước khi biết cloud -->`.

Cách dễ nhất là mở repo bằng Kiro, Cursor hoặc VS Code có Copilot rồi nhờ AI sửa, ví dụ:

- "Ở slide 8, đổi chú thích meme thành ..."
- "Thêm tên core team vào slide 5: An - Trưởng nhóm, Bình - Kỹ thuật, ..."
- "Thay meme ở slide 19 bằng ảnh `assets/memes/ten-anh.jpg`"

Ảnh meme đặt trong `slides/assets/memes/`. Ảnh thành viên, mã QR thì cũng bỏ vào `slides/assets/` rồi nhờ AI chèn.

Sửa xong thì commit và push lên nhánh `main`. Vercel tự cập nhật link chiếu sau khoảng 1 phút.

## Lưu ý

- Link Vercel là công khai. Không đưa số điện thoại, email cá nhân hay ảnh chưa xin phép vào slide.
- Không commit `tools/credentials.json`, `tools/token.json` (đã có trong `.gitignore`).

## Script trong `tools/`

| Script | Việc |
|---|---|
| `shoot_slides.ps1` | Chụp ảnh từng slide vào `slides/_shots/` để kiểm tra bố cục |
| `build_pptx.py` | Dựng file PowerPoint chỉnh sửa được (để import vào Canva) |
| `fetch_slide_assets.py` | Tải lại font, icon và meme |
| `update_gdoc.py` | Ghi kịch bản MC lên Google Doc (cần file OAuth riêng, không có trong repo) |
