const WEB_HOOK_URL_SCHOOL = 'https://datawrk.onluyen.vn/worker/exam/export-test';
const WEB_HOOK_URL_KHAO_THI = 'https://datawrk.onluyen.vn/worker/international-exam/export-test';
const WEB_HOOK_URL_SEND_TEAMS_MESSAGE = 'https://api-bot.onluyen.work/webhook/ACElwWdoyVMcudB8KsrtbA';
const DATA_EXAMS_SHEET_ID = '818320019';       //id sheet "Data thi": https://docs.google.com/spreadsheets/d/1AZrSkCs51xHnpIRm_Jf4lkrpWbtcShg5iWKcsU_y0rU/edit?gid=818320019#gid=818320019
const FOLLOW_EXAMS_SHEET_ID = '0';
const ID_FILE_ID_MANAGER_TEMPLATE = '1zjpFqAMF5NTARMLwNfe0JMlllenzlavbTRaQpNGkZsA';   //file template Id: https://docs.google.com/spreadsheets/d/1zjpFqAMF5NTARMLwNfe0JMlllenzlavbTRaQpNGkZsA/edit?gid=0#gid=0
const ID_FOLDER_ID_MANAGER = '1lqiBBORapnCBgyVP2w1tesxNeO2Ts-L0';     // https://drive.google.com/drive/folders/1lqiBBORapnCBgyVP2w1tesxNeO2Ts-L0
const ID_FOLDER_REPORT_DOWNLOAD_MANAGER = '1HoWAKZ9eL9TxhNT4UC2jIc5OX_td9AA1';  // quản lý file BC tải về: https://drive.google.com/drive/folders/1HoWAKZ9eL9TxhNT4UC2jIc5OX_td9AA1
const ID_FOLDER_SBD = '1jP5wzZC6hH3AoESmpOolPnBUrqr4ddcu';
const ID_FOLDER_ACC = '1VxcMpzlMxH-CHTDycZliT0dQUs53dOTb';
const WEBHOOK_URL = "https://api-bot.onluyen.work/webhook/ACElwWdoyVMcudB8KsrtbA";
// const TEAMS_TARGET_GROUP_NAME = 'Cấu hình, check view đề trường/sở';
const TEAMS_TARGET_GROUP_NAME = 'TEST BOT';
// const TEAMS_TARGET_GROUP_NAME = 'Tool Data';
// const EXAM_MANAGER_FILE_ID = '10YvLkba7Q3a4vV474pwo7kY3TRLbbCIkcKhPufj5DCw'; // sheet product
const EXAM_MANAGER_FILE_ID  = '1Gb8bjESCG7fupUVFEvAojNjOobzrKhTr23iu4GaQ9zs';   // sheet test(thay bằng sheet product):  https://docs.google.com/spreadsheets/d/1Gb8bjESCG7fupUVFEvAojNjOobzrKhTr23iu4GaQ9zs/edit?gid=1059432895#gid=1059432895
const EXAM_MANAGER_SHEET_ID = '1059432895';                               // id của file "1.1 Chi tiết kì thi"
const TEAMS_EMAIL_RECIVER_ERROR_MESSAGE = 'thambt@edmicro.vn';
const TEMPLATE_FILE_DOWNLOAD_REPORT = '17H-wuo0tuljPpHZeSn3_iqaY47d7Xt-AmV46wP6jxvk'; // template báo cáo thô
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

const WEBHOOK_GET_DATA_CAU_HINH = 'http://54.179.87.223/api/v2/de-thi'; // api lấy cấu hình của kỳ thi
const WEBHOOK_POST_THU_TU = 'http://54.179.87.223/api/v2/thu-tu'; // API đẩy thứ tự câu hỏi trước giờ thi 5 phút
const WEBHOOK_GET_BAO_CAO_TRANG_THAI = 'http://54.179.87.223/api/v2/bao-cao'; // API kiểm tra trạng thái báo cáo sau giờ kết thúc thi 1 tiếng
const API_TOKEN_CAU_HINH = 'XwpRIl9EaxrHf3haxQd9txBwjA98UE_y';       // X-Api-Token xác thực API lấy cấu hình
const ID_FOLDER_BAO_CAO_LUU_TRU = '13DIFHPb129X8lvmQXFEo7Ndidx5JfgPM';     // Folder lưu trữ file báo cáo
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
    ID_KY_THI:                  1,  // Cột B (1): Mã kỳ thi (VD: TRUONG - 034)
    ID_TRUONG:                  2,  // Cột C (2): ID trường (schoolId)
    TEN_TRUONG:                 3,  // Cột D (3): Tên trường
    MON_THI:                    6,  // Cột G (1-based: 7) - Danh sách môn thi đăng ký
    KHOI:                       7,  // Cột H (7): Khối (10, 11, 12...)
    NGAY_THI:                   9,  // Cột J (9): Ngày thi
    THOI_GIAN_KET_THUC_BAI_THI: 10, // Cột K (10): Thời gian kết thúc bài thi (Danh sách MON, endTime, testId)
    LOAI:                       12, // Cột M (12): Đề ("Trường" / "Onluyen")
    LINK_FOLDER:                14, // Cột O (14): Link đề gốc / Link folder cha
    ID_KY_THI_CAU_HINH:         15, // Cột P (15): ID kỳ thi cấu hình (examId)
    LINK_ID:                    16, // Cột Q (16): Link file ID bài thi
    NHOM_KD:                    20, // Cột U (20): Tên nhóm kinh doanh nhận thông báo Teams
    LOAI_DE_TU_CHON:            21, // Cột V (21): Loại đề ("Tự chọn")
    MON_DA_CO_BAO_CAO:          22, // Cột W (22): DS Môn đã xuất BC (VD: TOAN, SINH)
    TT_XUAT_BC:                 23, // Cột X (1-based: 24) - Trạng thái xuất BC ("Sẵn sàng xuất BC", "Đã xuất BC", "Lỗi xuất BC")
    TRANG_THAI_TONG:            28, // Cột AC (1-based: 29) - Báo cáo ("Done"...)
    GUI_THONG_TIN_CAU_HINH:     29, // Cột AD (29): Gửi thông tin cấu hình
    ID_FILE_TEMPLATE_BC:        32, // Cột AG (32): ID file template BC
    ID_FILE_TK:                 35, // Cột AJ (35): ID file TK
    URL_FILE_TK:                36, // Cột AK (36): Url file TK
    URL_FILE_BC_TAI_VE:         38, // Cột AM (38): Url File BC tải về
    ID_FILE_BC_TAI_VE:          39, // Cột AN (39): ID file BC tải về
    FILE_BAO_CAO_LUU_TRU:       40, // Cột AO (40): File báo cáo thi lưu trữ (dùng chung cho tất cả các môn của dòng)
    FILE_BAO_CAO_THI:           41, // Cột AP: File báo cáo thi (bản copy values lưu trong ID_FOLDER_REPORT_DOWNLOAD_MANAGER)
    NOI_DUNG_CAU_HINH_CU:       50  // Cột AY (50): msg sent - Nội dung tin nhắn cấu hình đã gửi lần trước
};