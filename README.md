# Office2PDF Batch Converter

**Office2PDF Batch Converter** là công cụ mã nguồn mở hỗ trợ chuyển đổi hàng loạt tài liệu Microsoft Word (`.doc`, `.docx`) và PowerPoint (`.ppt`, `.pptx`) sang định dạng PDF.

Ứng dụng được phát triển bằng Python với giao diện Tkinter, sử dụng **Microsoft Office COM Automation** để tương tác trực tiếp với Word và PowerPoint đã cài đặt trên máy tính.

Với cơ chế xử lý cục bộ, công cụ giúp tự động hóa quá trình chuyển đổi nhiều tài liệu, đồng thời tận dụng khả năng xuất PDF tích hợp sẵn của Microsoft Office nhằm duy trì bố cục và định dạng của tài liệu gốc.

---

## Mục lục

- [Giới thiệu](#-giới-thiệu)
- [Tính năng chính](#-tính-năng-chính)
- [Yêu cầu hệ thống](#-yêu-cầu-hệ-thống)
- [Hướng dẫn sử dụng](#-hướng-dẫn-sử-dụng)
- [Hướng dẫn cài đặt và Build](#-hướng-dẫn-cài-đặt-và-build)
- [Cơ chế hoạt động](#-cơ-chế-hoạt-động)
- [Cấu trúc dự án](#-cấu-trúc-dự-án)
- [Xử lý sự cố](#-xử-lý-sự-cố)
- [Đóng góp](#-đóng-góp)
- [Tác giả](#-tác-giả)

---

## Giới thiệu

Việc chuyển đổi nhiều tài liệu Word và PowerPoint sang PDF thường tốn thời gian nếu phải thực hiện thủ công từng file.

Office2PDF Batch Converter được xây dựng nhằm giải quyết vấn đề này thông qua một giao diện đơn giản, cho phép người dùng lựa chọn nhiều tài liệu và tự động chuyển đổi trong một lần thực hiện.

**Mục tiêu của dự án:**

- Tự động hóa quá trình chuyển đổi tài liệu Office sang PDF.
- Hỗ trợ xử lý nhiều file trong cùng một phiên làm việc.
- Tận dụng bộ máy xuất PDF gốc của Microsoft Office.
- Không yêu cầu tải tài liệu lên máy chủ bên ngoài.
- Giảm thiểu thao tác thủ công và tiết kiệm thời gian.

---

## Tính năng chính

### 1. Chuyển đổi hàng loạt (Batch Conversion)

- Hỗ trợ lựa chọn nhiều tài liệu cùng lúc.
- Tự động xử lý lần lượt từng file trong danh sách.
- Hiển thị tiến trình chuyển đổi thông qua Progress Bar.
- Giúp tiết kiệm thời gian so với thao tác chuyển đổi thủ công.

### 2. Hỗ trợ nhiều định dạng tài liệu

Hỗ trợ chuyển đổi các định dạng Microsoft Office phổ biến:

| Định dạng đầu vào | Định dạng đầu ra |
|---|---|
| `.doc` | `.pdf` |
| `.docx` | `.pdf` |
| `.ppt` | `.pdf` |
| `.pptx` | `.pdf` |

### 3. Xuất PDF thông qua Microsoft Office

- Sử dụng COM Automation để điều khiển Microsoft Word và PowerPoint.
- Tận dụng chức năng xuất PDF tích hợp của Office.
- Hỗ trợ duy trì bố cục, hình ảnh, bảng biểu và định dạng tài liệu.
- Hạn chế các sai lệch thường gặp khi sử dụng công cụ chuyển đổi không tương thích với Office.

### 4. Giao diện nhẹ và trực quan

- Xây dựng bằng Tkinter.
- Giao diện tối giản, dễ sử dụng.
- Không yêu cầu kiến thức lập trình.
- Hiển thị tiến trình xử lý để người dùng theo dõi.

### 5. Tối ưu tài nguyên hệ thống

- Khởi tạo các đối tượng Office khi cần thiết (Lazy Loading).
- Tái sử dụng tiến trình Office trong quá trình xử lý khi phù hợp.
- Giải phóng tài nguyên sau khi hoàn tất chuyển đổi.
- Hạn chế việc khởi tạo nhiều tiến trình Word hoặc PowerPoint không cần thiết.

### 6. Hoạt động Offline và bảo mật dữ liệu

- Không yêu cầu kết nối Internet.
- Không tải tài liệu lên máy chủ bên ngoài.
- Toàn bộ quá trình xử lý diễn ra trực tiếp trên máy tính cá nhân.
- Dữ liệu tài liệu được xử lý thông qua Microsoft Office cài đặt trên thiết bị.

---

## Yêu cầu hệ thống

### Đối với người dùng

| Thành phần | Yêu cầu |
|---|---|
| Hệ điều hành | Windows 10 / Windows 11 |
| Microsoft Office | Đã cài đặt Word và PowerPoint |
| Kết nối Internet | Không bắt buộc |
| Bộ nhớ | Phụ thuộc số lượng và dung lượng tài liệu |

**Lưu ý:** Windows 7 chỉ nên được hỗ trợ nếu phiên bản Python, pywin32, PyInstaller và Microsoft Office sử dụng tương thích với hệ điều hành này.

### Đối với nhà phát triển

- Python 3.x tương thích với các dependencies của dự án.
- Microsoft Office Desktop.
- pip.
- Terminal hoặc Command Prompt.

---

## Hướng dẫn sử dụng

### 1. Khởi chạy ứng dụng

Nếu đã có file `DocToPDF.exe`, bạn chỉ cần mở ứng dụng để bắt đầu sử dụng.

Không cần cài đặt Python hoặc các thư viện lập trình trên máy người dùng nếu file EXE đã được đóng gói đầy đủ.

### 2. Thiết lập thư mục lưu PDF

1. Nhấn nút **1. Thiết lập thư mục lưu PDF...**
2. Chọn thư mục trên máy tính để lưu các file PDF sau khi chuyển đổi.
3. Xác nhận thư mục đã chọn.

### 3. Chọn tài liệu và bắt đầu chuyển đổi

1. Nhấn nút **2. Chọn File Cần Chuyển & Bắt Đầu**.
2. Chọn một hoặc nhiều tài liệu cần chuyển đổi.
3. Hệ thống tự động xử lý danh sách tài liệu.
4. Theo dõi tiến trình thông qua Progress Bar.
5. Sau khi hoàn tất, truy cập thư mục đích để kiểm tra các file PDF.

### 4. Một số lưu ý khi sử dụng

- Thư mục lưu PDF cần được thiết lập lại sau mỗi lần khởi động ứng dụng nếu đường dẫn không được lưu vào cấu hình.
- Không nên đóng ứng dụng trong khi quá trình chuyển đổi đang diễn ra.
- Không mở hoặc chỉnh sửa các tài liệu nguồn bằng Word/PowerPoint trong lúc ứng dụng đang xử lý chúng.
- Đảm bảo Microsoft Office hoạt động bình thường trước khi bắt đầu chuyển đổi.
- Kiểm tra dung lượng ổ đĩa và quyền ghi tại thư mục đích.

---

## Hướng dẫn cài đặt và Build

Dành cho lập trình viên muốn tải source code, chỉnh sửa chức năng hoặc tự đóng gói ứng dụng.

### 1. Clone repository

```bash
git clone <REPOSITORY_URL>
```

Di chuyển vào thư mục dự án:

```bash
cd <PROJECT_DIRECTORY>
```

### 2. Tạo môi trường ảo Python

```bash
python -m venv .venv
```

Kích hoạt môi trường ảo trên Windows:

```bash
.venv\Scripts\activate
```

### 3. Cài đặt dependencies

```bash
pip install pywin32 pyinstaller
```

Trong đó:

| Thư viện | Chức năng |
|---|---|
| `pywin32` | Cung cấp khả năng tương tác với Windows COM Automation và Microsoft Office |
| `pyinstaller` | Đóng gói ứng dụng Python thành file thực thi `.exe` |

### 4. Chạy ứng dụng từ source code

```bash
python <ENTRY_FILE>.py
```

Thay `<ENTRY_FILE>` bằng tên file Python khởi chạy thực tế của dự án.

### 5. Đóng gói ứng dụng thành EXE

Sử dụng PyInstaller:

```bash
pyinstaller --onefile --windowed --name DocToPDF <ENTRY_FILE>.py
```

Giải thích các tham số:

- `--onefile`: Đóng gói ứng dụng thành một file EXE duy nhất.
- `--windowed`: Không hiển thị cửa sổ Console khi chạy ứng dụng GUI.
- `--name DocToPDF`: Đặt tên file thực thi.

Sau khi đóng gói thành công, file EXE được tạo trong thư mục:

```text
dist/
└── DocToPDF.exe
```

**Lưu ý:** PyInstaller chỉ đóng gói ứng dụng Python và dependencies. Người dùng vẫn cần cài đặt Microsoft Office Desktop tương thích để sử dụng chức năng chuyển đổi thông qua COM Automation.

---

## Cơ chế hoạt động

Office2PDF Batch Converter sử dụng Microsoft Office COM Automation thay vì tự xây dựng bộ máy chuyển đổi tài liệu sang PDF.

Quy trình xử lý tổng quát:

```mermaid
flowchart TD
    A["Khởi chạy ứng dụng"] --> B["Thiết lập thư mục lưu PDF"]
    B --> C["Chọn danh sách tài liệu"]
    C --> D["Phân loại định dạng tài liệu"]
    D --> E{"Loại tài liệu?"}
    E -->|"DOC / DOCX"| F["Khởi tạo Word COM"]
    E -->|"PPT / PPTX"| G["Khởi tạo PowerPoint COM"]
    F --> H["Mở tài liệu"]
    G --> H
    H --> I["Xuất tài liệu sang PDF"]
    I --> J["Đóng tài liệu"]
    J --> K["Cập nhật tiến trình"]
    K --> L{"Còn tài liệu?"}
    L -->|"Có"| D
    L -->|"Không"| M["Giải phóng tài nguyên"]
    M --> N["Hoàn tất"]
```

**Nguyên lý chính:**

1. Tiếp nhận danh sách tài liệu từ người dùng.
2. Xác định định dạng của từng tài liệu.
3. Khởi tạo hoặc sử dụng đối tượng COM tương ứng với Word hoặc PowerPoint.
4. Mở tài liệu bằng Microsoft Office.
5. Gọi chức năng xuất PDF tích hợp của Office.
6. Đóng tài liệu và cập nhật trạng thái xử lý.
7. Giải phóng các đối tượng COM sau khi hoàn tất.

---

## Cấu trúc dự án

```text
Office2PDF/
│
├── DocToPDF.py             # File khởi chạy ứng dụng (nếu sử dụng tên này)
├── Assets/                 # Tài nguyên giao diện
│
├── dist/                   # File EXE sau khi build
├── build/                  # Dữ liệu trung gian của PyInstaller
│
├── .venv/                  # Môi trường Python ảo
│
└── README.md               # Tài liệu hướng dẫn dự án
```

*Lưu ý: Cấu trúc trên mang tính minh họa. Cần đối chiếu với source code thực tế trước khi sử dụng.*

---

## Xử lý sự cố

### 1. Lỗi không thể kết nối Microsoft Word hoặc PowerPoint

**Nguyên nhân có thể:**
- Máy tính chưa cài đặt Microsoft Office Desktop.
- Office chưa được kích hoạt hoặc đang gặp lỗi.
- COM Automation chưa được khởi tạo thành công.

**Cách xử lý:**
- Kiểm tra Microsoft Office.
- Mở Word hoặc PowerPoint thủ công để xác nhận ứng dụng hoạt động bình thường.
- Khởi động lại phần mềm và thử lại.

### 2. Tiến trình WINWORD.EXE hoặc POWERPNT.EXE bị treo

**Nguyên nhân có thể:**
- Office gặp lỗi khi mở hoặc xuất tài liệu.
- Tài liệu nguồn có vấn đề.
- Một hộp thoại xác nhận hoặc cảnh báo đang chờ xử lý ở chế độ nền.

**Cách xử lý:**

1. Nhấn `Ctrl + Shift + Esc` để mở Task Manager.
2. Tìm tiến trình `WINWORD.EXE` hoặc `POWERPNT.EXE` bị treo.
3. Kiểm tra và đóng các tiến trình bị kẹt.
4. Khởi động lại ứng dụng và thử chuyển đổi lại.

> Cảnh báo: Không kết thúc các tiến trình Office đang được người dùng sử dụng cho công việc khác. Việc End Task có thể làm mất dữ liệu chưa lưu.

### 3. File PDF xuất ra không đúng định dạng

**Nguyên nhân có thể:**
- Máy tính thiếu font chữ được sử dụng trong tài liệu.
- Phiên bản Office giữa các máy khác nhau.
- Tài liệu nguồn có liên kết hoặc thành phần bên ngoài.
- Thiết lập trang in hoặc bố cục tài liệu chưa chính xác.

**Cách xử lý:**
- Cài đặt đầy đủ font chữ cần thiết.
- Kiểm tra lại tài liệu nguồn bằng Microsoft Office.
- Thử xuất PDF trực tiếp từ Word hoặc PowerPoint để đối chiếu kết quả.

---

## Đóng góp

Mọi đóng góp nhằm cải thiện chất lượng và mở rộng chức năng của dự án đều được hoan nghênh.

Nếu phát hiện lỗi hoặc có đề xuất tính năng mới:

1. Tạo Issue để mô tả vấn đề.
2. Fork repository.
3. Tạo branch riêng cho thay đổi.
4. Commit và Push source code.
5. Gửi Pull Request để đề xuất tích hợp.

---

## Tác giả

**Vũ Minh Quân**

Sinh viên – Đại học Xây dựng Hà Nội (HUCE).

- GitHub: [@vuminhquan26](https://github.com/vuminhquan26)

---

<p align="center">
  <strong>Office2PDF Batch Converter</strong><br>
  <i>Batch Conversion – Offline Processing – Simple and Efficient.</i>
</p>
