# Kalodata TikTok Shop VN — Daily Auto Sync (GitHub Actions, 08:00 AM GMT+7)

Tự động kéo dữ liệu **TikTok Shop Việt Nam** (ngành **Health & Beauty**: `Chăm sóc sắc đẹp & Chăm sóc cá nhân` + `Sức khỏe`) từ **Kalodata** vào **08:00 sáng hằng ngày** (kể cả khi tắt laptop), tạo **1 file Google Sheet duy nhất/ngày** giữ nguyên format chuẩn 8 tab như bản `2026-12-08` và lưu thẳng vào thư mục **TikTok Shop** trên Google Drive của NINA Group.

## Format đầu ra (giữ y nguyên bản `2026-12-08`)
- **Tên file:** `Kalodata_TikTok_Health_Beauty_VN_YYYY-MM-DD` (ngày `Hôm qua` / `T-1`)
- **Thư mục Drive đích:** `1_dN1cXhArnbiCtnp-gfTNJYIWJmAmYnd` (`TikTok Shop`)
- **Đủ 8 tab:**
  1. `Daily_Overview` (Tổng quan ngành, Channel Split, Content Split với công thức động `=SUM(...)`, và Danh mục tab)
  2. `Products_1D`
  3. `Shops_1D`
  4. `Creators_1D`
  5. `Videos_1D`
  6. `Livestreams_1D`
  7. `Brands_7D`
  8. `Categories_7D`

> **Lưu ý về Quota xuất Kalodata:** Mặc định cron chạy `EXPORT_LIMIT=20` cho 5 tab có hộp thoại chọn số dòng (`/product`, `/shop`, `/creator`, `/brand`, `/category`) + 100 dòng cho `/video` & `/livestream` (~300 mục/ngày để tránh cạn quota tháng trong 3 ngày). Khi chạy tay qua nút **Run workflow**, bạn có thể đổi thành `100` bất cứ lúc nào.

---

## Hướng dẫn cài đặt 1 lần duy nhất (~10 phút — 100% Miễn phí)

### Bước 1: Tạo khóa Google Service Account (miễn phí, không cần thẻ Visa)
1. Vào [Google Cloud Console](https://console.cloud.google.com/) (đăng nhập bằng Gmail hoặc email công ty) → tạo 1 Project mới (vd: `nina-kalodata-sync`).
2. Vào **APIs & Services → Library**, bấm **Enable** 2 API sau:
   - **Google Drive API**
   - **Google Sheets API**
3. Vào **IAM & Admin → Service Accounts → Create Service Account** → đặt tên `kalodata-bot` → bấm **Done**.
4. Bấm vào Service Account vừa tạo → tab **Keys → Add Key → Create new key → JSON** → tải file `.json` về máy.
5. **Share quyền Google Drive:** Copy địa chỉ email của Service Account (dạng `kalodata-bot@....iam.gserviceaccount.com`) → mở thư mục **TikTok Shop** trên Google Drive (`https://drive.google.com/drive/folders/1_dN1cXhArnbiCtnp-gfTNJYIWJmAmYnd`) → bấm **Share** và cấp quyền **Content Manager** *(hoặc Editor)* cho email đó.
   - *(Nếu tổ chức NINA chặn thêm tài khoản ngoài domain vào Shared Drive, dùng phương án dự phòng OAuth bên dưới bằng lệnh `python tools/encode_google_secret.py oauth client_secret.json`.)*
6. Mã hóa file `.json` thành 1 dòng Base64:
   ```powershell
   python tools/encode_google_secret.py service-account "C:\duong\dan\den\file-sa.json"
   ```
   File kết quả nằm ở `out/GOOGLE_SERVICE_ACCOUNT_B64.txt`.

### Bước 2: Lấy phiên đăng nhập Kalodata 1 lần
1. Bấm đúp file `tools\1_export_kalodata_session.bat` (hoặc chạy bằng `Win + R`).
2. Cửa sổ Chrome mở trang Kalodata → **đăng nhập vào hẳn trang dữ liệu** → **đóng cửa sổ Chrome đó lại** → quay lại cửa sổ đen nhấn phím bất kỳ.
3. Script tự xác thực phiên và mở sẵn file `out/KALODATA_STORAGE_STATE_B64.txt`.

### Bước 3: Đưa lên GitHub Private Repo & chạy test ngay
1. Vào [github.com/new](https://github.com/new) → tạo **1 Repo mới ở chế độ `Private`** (bắt buộc chọn Private!).
2. Đẩy thư mục `kalodata-tiktok-daily-gh` này lên repo đó (xem lệnh `git` bên dưới).
3. Trong repo GitHub → vào **Settings → Secrets and variables → Actions → New repository secret**, thêm đúng **2 Secret**:
   - `KALODATA_STORAGE_STATE_B64` ← dán toàn bộ 1 dòng trong `out/KALODATA_STORAGE_STATE_B64.txt`
   - `GOOGLE_SERVICE_ACCOUNT_B64` ← dán toàn bộ 1 dòng trong `out/GOOGLE_SERVICE_ACCOUNT_B64.txt` *(hoặc dùng `GOOGLE_OAUTH_TOKEN_B64` nếu chạy OAuth)*
4. Vào tab **Actions** → chọn **Daily Kalodata TikTok Shop VN Sync (08:00 GMT+7)** → bấm **Run workflow** để test ngay lập tức!

```powershell
cd "c:\Users\ASUS\Downloads\Web 3D trang sức\kalodata-tiktok-daily-gh"
git init -b main
git add .
git commit -m "Init Kalodata TikTok Shop VN daily sync"
git remote add origin https://github.com/<TEN_USER_CUA_BAN>/<TEN_REPO_PRIVATE>.git
git push -u origin main
```

---

## Khi phiên Kalodata hết hạn (sau vài tuần)
Chỉ cần bấm đúp lại `tools\1_export_kalodata_session.bat` → copy chuỗi mới cập nhật vào Secret `KALODATA_STORAGE_STATE_B64` trên GitHub (mất ~30 giây).

## Nếu sau này chuyển sang VPS Việt Nam / PC văn phòng 24/7
Dùng **y nguyên** file `sync_kalodata_tiktok.py` với cờ `--profile-dir` (không cần sửa code):
```powershell
python sync_kalodata_tiktok.py --profile-dir "C:\path\to\pw_profile" --out-dir out
```
