const WEB_HOOK_URL_SCHOOL = 'https://datawrk.onluyen.vn/worker/exam/export-test';
const WEB_HOOK_URL_KHAO_THI = 'https://datawrk.onluyen.vn/worker/international-exam/export-test';
const WEB_HOOK_URL_SEND_TEAMS_MESSAGE = 'https://api-bot.onluyen.work/webhook/ACElwWdoyVMcudB8KsrtbA';
const DATA_EXAMS_SHEET_ID = '818320019';
const FOLLOW_EXAMS_SHEET_ID = '0';
const ID_FILE_ID_MANAGER_TEMPLATE = '1zjpFqAMF5NTARMLwNfe0JMlllenzlavbTRaQpNGkZsA';
const ID_FOLDER_ID_MANAGER = '1lqiBBORapnCBgyVP2w1tesxNeO2Ts-L0';
const ID_FOLDER_REPORT_DOWNLOAD_MANAGER = '1HoWAKZ9eL9TxhNT4UC2jIc5OX_td9AA1';
const ID_FOLDER_SBD = '1jP5wzZC6hH3AoESmpOolPnBUrqr4ddcu';
const ID_FOLDER_ACC = '1VxcMpzlMxH-CHTDycZliT0dQUs53dOTb';
const WEBHOOK_URL = "https://api-bot.onluyen.work/webhook/ACElwWdoyVMcudB8KsrtbA";
// const TEAMS_TARGET_GROUP_NAME = 'Cấu hình, check view đề trường/sở';
const TEAMS_TARGET_GROUP_NAME = 'TEST BOT';
// const TEAMS_TARGET_GROUP_NAME = 'Tool Data';
// const EXAM_MANAGER_FILE_ID = '10YvLkba7Q3a4vV474pwo7kY3TRLbbCIkcKhPufj5DCw'; // sheet product
const EXAM_MANAGER_FILE_ID  = '1Gb8bjESCG7fupUVFEvAojNjOobzrKhTr23iu4GaQ9zs';   // sheet test
const EXAM_MANAGER_SHEET_ID = '1059432895';                               // id của file "1.1 Chi tiết kì thi"
const TEAMS_EMAIL_RECIVER_ERROR_MESSAGE = 'thambt@edmicro.vn';
const TEMPLATE_FILE_DOWNLOAD_REPORT = '17H-wuo0tuljPpHZeSn3_iqaY47d7Xt-AmV46wP6jxvk';
const TEMPLATE_SHEET_DOWNLOAD_REPORT = '0';
const ACC_SHEET_NAME = 'Danh sách HS toàn trường';
const REPORT_STD_LIST_SHEET_ID = '287227908';
const REPORT_STD_LIST_SHEET_ID_DGNL = '572164596';
const REPORT_TEMP_SHEET_ID = '579905662';
const REPORT_SUMMARY_SHEET_ID = '1361268042';
const PD_GID = '1818189179';
const TU_DUY_DINH_LUONG_GID = '272390898';
const TU_DUY_DINH_LUONG_SHEET_NAME = 'Tư duy Định lượng';
const TU_DUY_DINH_TINH_GID = '1185126305';
const TU_DUY_DINH_TINH_SHEET_NAME = 'Tư duy Định tính';
const TIENG_ANH_GID = '1013799333';
const TIENG_ANH_SHEET_NAME = 'Tiếng Anh';
const KHOA_HOC_GID = '701293528';
const SUMMARY_GID = '433707677';
const STATISTICS_GID = '1464445360';

const WEBHOOK_GET_DATA_CAU_HINH = 'https://ipwfffxqwylcwptojhw4bz5aui0hdjbs.lambda-url.ap-southeast-1.on.aws/exams'; // api lấy cấu hình của kỳ thi
const VIEW_ANSWER = {
    0: "Không cho xem kết quả",
    1: "Chỉ cho xem kết quả tổng hợp",
    2: "Cho xem kết quả tổng hợp và chi tiết từng câu khi hoàn thành bài",
    3: "Cho xem kết quả tổng hợp và chi tiết từng câu khi kết thúc kỳ thi"
};

// Khai báo hằng số trả BC về file KD
const SUMMARY_REPORT_FILE_ID = '1LwcJ6LqjNXXDwodSiN-LC9dugA7Z64RXjrbYAsBfE8g';
const SUMMARY_FILE_SETTING_SHEET_ID = '546185212';
const BUSINESS_EXAM_REPORT_SHEET_NAME = 'DS BC Thi';

// Khai báo các hằng số gửi tin nhắn Teams
const MAX_RETRIES = 10;         // Số lần thử tối đa
const RETRY_DELAY = 7000;       // Nghỉ 7 giây giữa các lần thử

const ID_FOLDER_EXAM_SCHOOL = '1sz_12a8UGbkn3FmVJtiiG5lfisXCJ53Q';

const FOLLOW_EXAMS_SHEET_NAME = 'Theo dõi';
const ROW_FOLLOW_EXAMS_START = 3;

// Khai báo các cột trong sheet "Theo dõi" (0-based: A=0)
const COL_FOLLOW_EXAMS = {
    TEN_TRUONG:             3,  // Cột D: Tên trường → làm tên folder chính
    KHOI:                   7,  // Cột H: Khối (10, 11, 12...) → tạo subfolder "Khối XX"
    NGAY_THI:               9,  // Cột J: Ngày (lấy ngày đầu tiên) → tạo folder ngày
    LOAI:                   11, // Cột L: Loại → chỉ xử lý khi = "Trường"
    LINK_FOLDER:            13, // Cột N: Ghi link folder cha vào đây
    ID_KY_THI_CAU_HINH:     14, // Cột O: ID kỳ thi cấu hình
    LINK_ID:                15, // Cột P: Link file ID bài thi
    NHOM_KD:                19, // Cột T: Tên nhóm kinh doanh nhận thông báo Teams
    GUI_THONG_TIN_CAU_HINH: 26, // Cột AA: Trạng thái gửi thông tin cấu hình (Chờ gửi / Đã gửi / Gửi lỗi)
    NOI_DUNG_CAU_HINH_CU:   46  // Cột AU: Lưu nội dung tin nhắn cấu hình đã gửi lần trước để so sánh diff
};