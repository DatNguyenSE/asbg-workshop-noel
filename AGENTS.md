# Hướng dẫn cho AI khi sửa repo này

Repo chứa slide HTML và kịch bản MC tiếng Việt cho buổi workshop AWS của ASBG FPT. Người nhờ sửa thường không biết code.

## Slide (`slides/index.html`)

- Một file HTML duy nhất, không có build step. Vercel phục vụ thẳng thư mục `slides/`.
- Khung slide cố định 1920x1080, tự co theo màn hình. Mỗi slide là `<section class="slide">`, có comment `<!-- số. tên -->` ở trên.
- Dùng lại các class có sẵn, không thêm framework hay thư viện:
  - Bố cục: `split`, `split wide-left`, `split wide-right`, `center`, `stack`
  - Chữ: `h1`, `h2`, `h3`, `lead`, `kicker`, `hl` (tô màu cam)
  - Khối: `card`, `card accent`, `chip`, `ticks` (danh sách có icon), `placeholder`
  - Meme: `<figure class="meme">` + `<span class="cap top|bottom">` (chữ trắng viền đen) hoặc thêm `ink` (chữ đen trên nền trắng của meme)
  - Hiệu ứng xuất hiện: class `anim` và `style="--d:n"` để đặt thứ tự
- Icon dùng Phosphor bold: `<i class="ph-bold ph-ten-icon"></i>`.
- Chỉ dùng một màu nhấn là cam `--accent`. Không dùng dấu gạch dài (—, –).
- Tiêu đề font Anton dễ bị dấu tiếng Việt đè lên dòng trên. Giữ `line-height` hiện có, đừng giảm.
- Sau khi sửa, chạy `powershell -ExecutionPolicy Bypass -File tools/shoot_slides.ps1 -From n -To n` rồi xem ảnh trong `slides/_shots/` để kiểm tra chữ không tràn, không đè lên nhau.

## Kịch bản (`kich-ban-mc-v2.md`)

- Văn phong bình thường, thân thiện, không đùa quá đà.
- Nội dung slide phải khớp với kịch bản (thời gian, luật chơi, cách tính điểm).

## Không được làm

- Không commit `tools/credentials.json`, `tools/token.json`, `backups/`.
- Không đưa thông tin cá nhân (số điện thoại, email riêng) vào slide vì link chiếu là công khai.
