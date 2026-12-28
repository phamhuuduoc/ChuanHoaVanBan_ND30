namespace ADD_in_TTVB
{
    partial class RibbonVanBan : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public RibbonVanBan()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        private void InitializeComponent()
        {
            this.tab1 = this.Factory.CreateRibbonTab();
            this.group1 = this.Factory.CreateRibbonGroup();
            this.sbtnChuanHoaND30 = this.Factory.CreateRibbonSplitButton();
            this.btnChuanHoaTrang = this.Factory.CreateRibbonButton();
            this.btnChuanHoaDoanVan = this.Factory.CreateRibbonButton();
            this.btnDanhSoTrang = this.Factory.CreateRibbonButton();
            this.btnChuanHoaBang = this.Factory.CreateRibbonButton();
            this.btnChenQuocHieu = this.Factory.CreateRibbonButton();
            this.btnChenChuKyNoiNhan = this.Factory.CreateRibbonButton();
            this.btnChenChuKyGiaoVien = this.Factory.CreateRibbonButton();
            this.btnKiemTraTheThuc = this.Factory.CreateRibbonButton();
            this.btnCaiDat = this.Factory.CreateRibbonButton();

            this.groupPageLayout = this.Factory.CreateRibbonGroup();
            this.btnLatTrangDung = this.Factory.CreateRibbonButton();
            this.btnLatTrangNgang = this.Factory.CreateRibbonButton();
            this.btnTachTrangMoi = this.Factory.CreateRibbonButton();
            this.btnTachSection = this.Factory.CreateRibbonButton();
            this.btnCongCuChu = this.Factory.CreateRibbonButton();
            this.btnKiemTraChinhTa = this.Factory.CreateRibbonButton();
            this.btnCapNhat = this.Factory.CreateRibbonButton();

            this.grpDangChuanHoa = this.Factory.CreateRibbonGroup();
            this.sbtnChuanHoaDang = this.Factory.CreateRibbonSplitButton();
            this.btnDangChuanHoaTrang = this.Factory.CreateRibbonButton();
            this.btnDangChuanHoaDoanVan = this.Factory.CreateRibbonButton();
            this.btnDangDanhSoTrang = this.Factory.CreateRibbonButton();
            this.btnDangChuanHoaBang = this.Factory.CreateRibbonButton();
            this.btnDangChenTieuDe = this.Factory.CreateRibbonButton();
            this.btnDangChenChuKyNoiNhan = this.Factory.CreateRibbonButton();
            this.btnDangKiemTraTheThuc = this.Factory.CreateRibbonButton();
            this.btnDangCaiDat = this.Factory.CreateRibbonButton();

            this.tab1.SuspendLayout();
            this.group1.SuspendLayout();
            this.groupPageLayout.SuspendLayout();
            this.grpDangChuanHoa.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.Groups.Add(this.group1);
            this.tab1.Groups.Add(this.groupPageLayout);
            this.tab1.Groups.Add(this.grpDangChuanHoa);
            this.tab1.Label = "Thể Thức Văn Bản";
            this.tab1.Name = "tab1";
            // 
            // group1 (Chính quyền - NĐ 30)
            // 
            this.group1.Items.Add(this.sbtnChuanHoaND30);
            this.group1.Items.Add(this.btnChenQuocHieu);
            this.group1.Items.Add(this.btnChenChuKyNoiNhan);
            this.group1.Items.Add(this.btnChenChuKyGiaoVien);
            this.group1.Items.Add(this.btnKiemTraTheThuc);
            this.group1.Items.Add(this.btnCaiDat);
            this.group1.Label = "Chính quyền (NĐ 30)";
            this.group1.Name = "group1";
            // 
            // sbtnChuanHoaND30
            // 
            this.sbtnChuanHoaND30.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.sbtnChuanHoaND30.Items.Add(this.btnChuanHoaTrang);
            this.sbtnChuanHoaND30.Items.Add(this.btnChuanHoaDoanVan);
            this.sbtnChuanHoaND30.Items.Add(this.btnDanhSoTrang);
            this.sbtnChuanHoaND30.Items.Add(this.btnChuanHoaBang);
            this.sbtnChuanHoaND30.Label = "Chuẩn hóa NĐ 30";
            this.sbtnChuanHoaND30.Name = "sbtnChuanHoaND30";
            this.sbtnChuanHoaND30.ScreenTip = "Chuẩn hóa toàn bộ văn bản theo Nghị định 30/2020/NĐ-CP";
            this.sbtnChuanHoaND30.SuperTip = "Bấm trực tiếp để chuẩn hóa toàn bộ văn bản NĐ 30 (dọn phông, khoảng trắng, A4, bả" +
    "ng, đoạn, số trang, rà soát) trong 1 bước Undo; bấm mũi tên để chạy từng bước.";
            this.sbtnChuanHoaND30.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaTatCa_Click);
            // 
            // btnChuanHoaTrang
            // 
            this.btnChuanHoaTrang.Label = "Khổ A4 && Lề (NĐ 30)";
            this.btnChuanHoaTrang.Name = "btnChuanHoaTrang";
            this.btnChuanHoaTrang.ScreenTip = "Chuẩn hóa khổ A4 & lề trang NĐ 30";
            this.btnChuanHoaTrang.ShowImage = true;
            this.btnChuanHoaTrang.SuperTip = "Đặt khổ giấy A4 và lề chuẩn Nghị định 30 cho tất cả Section (giữ trang ngang nếu " +
    "có).";
            this.btnChuanHoaTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaTrang_Click);
            // 
            // btnChuanHoaDoanVan
            // 
            this.btnChuanHoaDoanVan.Label = "Đoạn văn (NĐ 30)";
            this.btnChuanHoaDoanVan.Name = "btnChuanHoaDoanVan";
            this.btnChuanHoaDoanVan.ScreenTip = "Chuẩn hóa đoạn văn nội dung (NĐ 30)";
            this.btnChuanHoaDoanVan.ShowImage = true;
            this.btnChuanHoaDoanVan.SuperTip = "Đặt Times New Roman 13-14pt, căn đều, thụt đầu dòng 1.27cm, giãn dòng 1.0-1.5 lin" +
    "es và bảo vệ bảng, tiêu đề, Căn cứ, Kính gửi, Nơi nhận.";
            this.btnChuanHoaDoanVan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaDoanVan_Click);
            // 
            // btnDanhSoTrang
            // 
            this.btnDanhSoTrang.Label = "Số trang (NĐ 30)";
            this.btnDanhSoTrang.Name = "btnDanhSoTrang";
            this.btnDanhSoTrang.ScreenTip = "Tùy chọn & Đánh số trang NĐ 30 (5 lựa chọn)";
            this.btnDanhSoTrang.ShowImage = true;
            this.btnDanhSoTrang.SuperTip = "Mở hộp thoại chọn 5 kiểu đánh số trang (Giữa trên chuẩn NĐ 30, Phải trên, Giữa dư" +
    "ới, Phải dưới, hoặc Gỡ số trang), ẩn trang đầu & số bắt đầu.";
            this.btnDanhSoTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDanhSoTrang_Click);
            // 
            // btnChuanHoaBang
            // 
            this.btnChuanHoaBang.Label = "Bảng biểu (NĐ 30)";
            this.btnChuanHoaBang.Name = "btnChuanHoaBang";
            this.btnChuanHoaBang.ScreenTip = "Chuẩn hóa bảng biểu dữ liệu (NĐ 30)";
            this.btnChuanHoaBang.ShowImage = true;
            this.btnChuanHoaBang.SuperTip = "Căn vừa bề rộng trang, viền đơn đen, chống cắt ngang dòng, lặp dòng tiêu đề khi s" +
    "ang trang và bỏ qua bảng Quốc hiệu/Ký tên.";
            this.btnChuanHoaBang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaBang_Click);
            // 
            // btnChenQuocHieu
            // 
            this.btnChenQuocHieu.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnChenQuocHieu.Label = "Quốc hiệu && Mẫu";
            this.btnChenQuocHieu.Name = "btnChenQuocHieu";
            this.btnChenQuocHieu.ScreenTip = "Chèn Quốc hiệu, Tiêu ngữ & Tạo mẫu NĐ 30";
            this.btnChenQuocHieu.ShowImage = true;
            this.btnChenQuocHieu.SuperTip = "Chọn loại văn bản theo Phụ lục I & III Nghị định 30/2020/NĐ-CP để chèn phần đầu h" +
    "oặc sinh khung văn bản hoàn chỉnh.";
            this.btnChenQuocHieu.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChenQuocHieu_Click);
            // 
            // btnChenChuKyNoiNhan
            // 
            this.btnChenChuKyNoiNhan.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnChenChuKyNoiNhan.Label = "Ký tên && Nơi nhận";
            this.btnChenChuKyNoiNhan.Name = "btnChenChuKyNoiNhan";
            this.btnChenChuKyNoiNhan.ScreenTip = "Chèn khối Ký tên & Nơi nhận (NĐ 30)";
            this.btnChenChuKyNoiNhan.ShowImage = true;
            this.btnChenChuKyNoiNhan.SuperTip = "Chèn bảng 2 cột không viền chuẩn Ô 9b (Nơi nhận 12pt nghiêng đậm) và Ô 7a-c (Quyề" +
    "n hạn, Họ tên người ký).";
            this.btnChenChuKyNoiNhan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChenChuKyNoiNhan_Click);
            // 
            // btnChenChuKyGiaoVien
            // 
            this.btnChenChuKyGiaoVien.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnChenChuKyGiaoVien.Label = "Ký tên Giáo viên";
            this.btnChenChuKyGiaoVien.Name = "btnChenChuKyGiaoVien";
            this.btnChenChuKyGiaoVien.ScreenTip = "Chèn khối ký tên Giáo viên (BGH - Tổ trưởng - Giáo viên)";
            this.btnChenChuKyGiaoVien.ShowImage = true;
            this.btnChenChuKyGiaoVien.SuperTip = "Chọn 1 trong 2 mẫu ký tên cho Giáo án/Kế hoạch (3 cột ngang hoặc 2 cột trên + BGH" +
    " dưới), tự do đổi chức danh và họ tên.";
            this.btnChenChuKyGiaoVien.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChenChuKyGiaoVien_Click);
            // 
            // btnKiemTraTheThuc
            // 
            this.btnKiemTraTheThuc.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnKiemTraTheThuc.Label = "Kiểm tra NĐ 30";
            this.btnKiemTraTheThuc.Name = "btnKiemTraTheThuc";
            this.btnKiemTraTheThuc.ScreenTip = "Kiểm tra lỗi thể thức Nghị định 30/2020/NĐ-CP";
            this.btnKiemTraTheThuc.ShowImage = true;
            this.btnKiemTraTheThuc.SuperTip = "Quét lỗi khổ giấy, lề, số trang, phông chữ, Tiêu ngữ, Căn cứ, khớp ký hiệu và ngà" +
    "y tháng chuẩn NĐ 30.";
            this.btnKiemTraTheThuc.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnKiemTraTheThuc_Click);
            // 
            // btnCaiDat
            // 
            this.btnCaiDat.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnCaiDat.Label = "Cấu hình NĐ 30";
            this.btnCaiDat.Name = "btnCaiDat";
            this.btnCaiDat.ScreenTip = "Cấu hình NĐ 30 (Cán bộ, Giáo viên, Cơ quan)";
            this.btnCaiDat.ShowImage = true;
            this.btnCaiDat.SuperTip = "Quản lý riêng đơn vị hành chính/trường học, thông số lề, cỡ chữ, giãn dòng theo N" +
    "ghị định 30/2020/NĐ-CP và sao lưu.";
            this.btnCaiDat.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCaiDat_Click);
            // 
            // groupPageLayout (Trang & Công cụ chung)
            // 
            this.groupPageLayout.Items.Add(this.btnLatTrangDung);
            this.groupPageLayout.Items.Add(this.btnLatTrangNgang);
            this.groupPageLayout.Items.Add(this.btnTachTrangMoi);
            this.groupPageLayout.Items.Add(this.btnTachSection);
            this.groupPageLayout.Items.Add(this.btnCongCuChu);
            this.groupPageLayout.Items.Add(this.btnKiemTraChinhTa);
            this.groupPageLayout.Items.Add(this.btnCapNhat);
            this.groupPageLayout.Label = "Trang && Công cụ chung";
            this.groupPageLayout.Name = "groupPageLayout";
            // 
            // btnLatTrangDung
            // 
            this.btnLatTrangDung.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnLatTrangDung.Label = "Lật trang Đứng";
            this.btnLatTrangDung.Name = "btnLatTrangDung";
            this.btnLatTrangDung.ScreenTip = "Lật RIÊNG trang tại con trỏ sang Đứng (tự nhận diện NĐ 30 / Đảng 05-HD)";
            this.btnLatTrangDung.ShowImage = true;
            this.btnLatTrangDung.SuperTip = "Chỉ lật đúng trang (hoặc bảng/vùng chọn) tại vị trí con trỏ sang Trang Đứng và tự" +
    " dùng đúng lề của văn bản đang mở (NĐ 30 hoặc Đảng 05-HD).";
            this.btnLatTrangDung.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnLatTrangDung_Click);
            // 
            // btnLatTrangNgang
            // 
            this.btnLatTrangNgang.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnLatTrangNgang.Label = "Lật trang Ngang";
            this.btnLatTrangNgang.Name = "btnLatTrangNgang";
            this.btnLatTrangNgang.ScreenTip = "Lật RIÊNG trang tại con trỏ sang Ngang (tự nhận diện NĐ 30 / Đảng 05-HD)";
            this.btnLatTrangNgang.ShowImage = true;
            this.btnLatTrangNgang.SuperTip = "Chỉ lật đúng trang (hoặc bảng/vùng chọn) tại vị trí con trỏ sang Trang Ngang, tự " +
    "căn lại bảng theo lề văn bản đang mở.";
            this.btnLatTrangNgang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnLatTrangNgang_Click);
            // 
            // btnTachTrangMoi
            // 
            this.btnTachTrangMoi.Label = "Ngắt trang";
            this.btnTachTrangMoi.Name = "btnTachTrangMoi";
            this.btnTachTrangMoi.ScreenTip = "Chèn ngắt trang (Page Break)";
            this.btnTachTrangMoi.ShowImage = true;
            this.btnTachTrangMoi.SuperTip = "Đẩy nội dung sau con trỏ sang trang mới (tự thoát khỏi bảng nếu đang ở trong bảng" +
    ").";
            this.btnTachTrangMoi.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTachTrangMoi_Click);
            // 
            // btnTachSection
            // 
            this.btnTachSection.Label = "Tách Section";
            this.btnTachSection.Name = "btnTachSection";
            this.btnTachSection.ScreenTip = "Tách Section sang trang mới (Next Page)";
            this.btnTachSection.ShowImage = true;
            this.btnTachSection.SuperTip = "Tách thành Section mới ở trang kế tiếp để định dạng riêng nhưng vẫn nối liền số t" +
    "rang.";
            this.btnTachSection.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTachSection_Click);
            // 
            // btnCongCuChu
            // 
            this.btnCongCuChu.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnCongCuChu.Label = "Chữ Việt && Số";
            this.btnCongCuChu.Name = "btnCongCuChu";
            this.btnCongCuChu.ScreenTip = "Chuyển mã TCVN3/VNI, Hoa/thường & Đọc số";
            this.btnCongCuChu.ShowImage = true;
            this.btnCongCuChu.SuperTip = "Chuyển đổi font TCVN3/VNI sang Unicode giữ nguyên định dạng, đổi HOA/thường và đọ" +
    "c số thành chữ tiếng Việt.";
            this.btnCongCuChu.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCongCuChu_Click);
            // 
            // btnKiemTraChinhTa
            // 
            this.btnKiemTraChinhTa.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnKiemTraChinhTa.Label = "Chính tả TV";
            this.btnKiemTraChinhTa.Name = "btnKiemTraChinhTa";
            this.btnKiemTraChinhTa.ScreenTip = "Soát lỗi chính tả tiếng Việt & Viết hoa (NĐ 30 / Đảng 05-HD)";
            this.btnKiemTraChinhTa.ShowImage = true;
            this.btnKiemTraChinhTa.SuperTip = "Quét toàn văn bản (hoặc vùng chọn), tự nhận diện chuẩn NĐ 30 / Đảng 05-HD, bắt lỗ" +
    "i chính tả từ ghép/vùng miền, dấu thanh mới, Telex, dính chữ & bôi màu trực tiếp.";
            this.btnKiemTraChinhTa.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnKiemTraChinhTa_Click);
            // 
            // btnCapNhat
            // 
            this.btnCapNhat.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnCapNhat.Label = "Cập nhật";
            this.btnCapNhat.Name = "btnCapNhat";
            this.btnCapNhat.ScreenTip = "Kiểm tra & Cập nhật Add-in";
            this.btnCapNhat.ShowImage = true;
            this.btnCapNhat.SuperTip = "Tự động kiểm tra, chuyển biểu tượng đám mây khi có phiên bản nâng cấp mới và hỗ t" +
    "rợ tải về cài đặt tự động.";
            this.btnCapNhat.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCapNhat_Click);
            // 
            // grpDangChuanHoa (Văn bản Đảng - 05-HD/VPTW)
            // 
            this.grpDangChuanHoa.Items.Add(this.sbtnChuanHoaDang);
            this.grpDangChuanHoa.Items.Add(this.btnDangChenTieuDe);
            this.grpDangChuanHoa.Items.Add(this.btnDangChenChuKyNoiNhan);
            this.grpDangChuanHoa.Items.Add(this.btnDangKiemTraTheThuc);
            this.grpDangChuanHoa.Items.Add(this.btnDangCaiDat);
            this.grpDangChuanHoa.Label = "Văn bản Đảng (05-HD)";
            this.grpDangChuanHoa.Name = "grpDangChuanHoa";
            // 
            // sbtnChuanHoaDang
            // 
            this.sbtnChuanHoaDang.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.sbtnChuanHoaDang.Items.Add(this.btnDangChuanHoaTrang);
            this.sbtnChuanHoaDang.Items.Add(this.btnDangChuanHoaDoanVan);
            this.sbtnChuanHoaDang.Items.Add(this.btnDangDanhSoTrang);
            this.sbtnChuanHoaDang.Items.Add(this.btnDangChuanHoaBang);
            this.sbtnChuanHoaDang.Label = "Chuẩn hóa Đảng 05-HD";
            this.sbtnChuanHoaDang.Name = "sbtnChuanHoaDang";
            this.sbtnChuanHoaDang.ScreenTip = "Chuẩn hóa toàn bộ văn bản Đảng (Hướng dẫn 05-HD/VPTW - 27/5/2026)";
            this.sbtnChuanHoaDang.SuperTip = "Bấm trực tiếp để chuẩn hóa toàn bộ văn bản Đảng (A4, bảng, đoạn 14-15pt, thụt 10m" +
    "m, giãn 18-22pt, số trang, rà soát 05-HD); bấm mũi tên để chạy từng bước.";
            this.sbtnChuanHoaDang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChuanHoaTatCa_Click);
            // 
            // btnDangChuanHoaTrang
            // 
            this.btnDangChuanHoaTrang.Label = "Khổ A4 && Lề (Đảng)";
            this.btnDangChuanHoaTrang.Name = "btnDangChuanHoaTrang";
            this.btnDangChuanHoaTrang.ScreenTip = "Chuẩn hóa khổ A4 & lề văn bản Đảng (05-HD/VPTW)";
            this.btnDangChuanHoaTrang.ShowImage = true;
            this.btnDangChuanHoaTrang.SuperTip = "Đặt khổ A4 và lề chuẩn Đảng (Trên 20, Dưới 20, Trái 30, Phải 15 mm; hỗ trợ lề đối" +
    " xứng in 2 mặt).";
            this.btnDangChuanHoaTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChuanHoaTrang_Click);
            // 
            // btnDangChuanHoaDoanVan
            // 
            this.btnDangChuanHoaDoanVan.Label = "Đoạn văn (Đảng)";
            this.btnDangChuanHoaDoanVan.Name = "btnDangChuanHoaDoanVan";
            this.btnDangChuanHoaDoanVan.ScreenTip = "Chuẩn hóa đoạn văn nội dung văn bản Đảng (05-HD/VPTW)";
            this.btnDangChuanHoaDoanVan.ShowImage = true;
            this.btnDangChuanHoaDoanVan.SuperTip = "Đặt Times New Roman 14-15pt, thụt đầu dòng 10mm (1.0cm), giãn dòng cố định 18-22p" +
    "t, bảo vệ Căn cứ, Kính gửi, Kính trình, Nơi nhận (gạch chân), *, -----.";
            this.btnDangChuanHoaDoanVan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChuanHoaDoanVan_Click);
            // 
            // btnDangDanhSoTrang
            // 
            this.btnDangDanhSoTrang.Label = "Số trang (Đảng)";
            this.btnDangDanhSoTrang.Name = "btnDangDanhSoTrang";
            this.btnDangDanhSoTrang.ScreenTip = "Tùy chọn & Đánh số trang Đảng (5 lựa chọn)";
            this.btnDangDanhSoTrang.ShowImage = true;
            this.btnDangDanhSoTrang.SuperTip = "Mở hộp thoại chọn 5 kiểu đánh số trang (Giữa trên chuẩn 05-HD, Phải trên, Giữa dư" +
    "ới, Phải dưới, hoặc Gỡ số trang), ẩn trang đầu & số bắt đầu.";
            this.btnDangDanhSoTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangDanhSoTrang_Click);
            // 
            // btnDangChuanHoaBang
            // 
            this.btnDangChuanHoaBang.Label = "Bảng biểu (Đảng)";
            this.btnDangChuanHoaBang.Name = "btnDangChuanHoaBang";
            this.btnDangChuanHoaBang.ScreenTip = "Chuẩn hóa bảng biểu văn bản Đảng";
            this.btnDangChuanHoaBang.ShowImage = true;
            this.btnDangChuanHoaBang.SuperTip = "Căn vừa bề rộng trang, viền đơn đen, chống cắt ngang dòng, lặp dòng tiêu đề và bỏ" +
    " qua bảng ĐẢNG CỘNG SẢN VIỆT NAM / Ký tên.";
            this.btnDangChuanHoaBang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChuanHoaBang_Click);
            // 
            // btnDangChenTieuDe
            // 
            this.btnDangChenTieuDe.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangChenTieuDe.Label = "Tiêu đề && Mẫu Đảng";
            this.btnDangChenTieuDe.Name = "btnDangChenTieuDe";
            this.btnDangChenTieuDe.ScreenTip = "Chèn ĐẢNG CỘNG SẢN VIỆT NAM & Tạo mẫu 05-HD/VPTW";
            this.btnDangChenTieuDe.ShowImage = true;
            this.btnDangChenTieuDe.SuperTip = "Chèn tiêu đề ĐẢNG CỘNG SẢN VIỆT NAM, dấu *, Số -LOẠI/CƠQUAN, ----- hoặc sinh khun" +
    "g văn bản Đảng (kể cả dấu Bản sao văn bản Phụ lục 3).";
            this.btnDangChenTieuDe.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChenTieuDe_Click);
            // 
            // btnDangChenChuKyNoiNhan
            // 
            this.btnDangChenChuKyNoiNhan.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangChenChuKyNoiNhan.Label = "Ký tên && Nơi nhận";
            this.btnDangChenChuKyNoiNhan.Name = "btnDangChenChuKyNoiNhan";
            this.btnDangChenChuKyNoiNhan.ScreenTip = "Chèn khối Nơi nhận (gạch chân) & Ký tên Đảng";
            this.btnDangChenChuKyNoiNhan.ShowImage = true;
            this.btnDangChenChuKyNoiNhan.SuperTip = "Chèn khối Nơi nhận (14pt đứng gạch chân, kết thúc ';', - Lưu ... .) và Quyền hạn/" +
    "Chức vụ/Họ tên chuẩn 05-HD/VPTW.";
            this.btnDangChenChuKyNoiNhan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChenChuKyNoiNhan_Click);
            // 
            // btnDangKiemTraTheThuc
            // 
            this.btnDangKiemTraTheThuc.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangKiemTraTheThuc.Label = "Kiểm tra 05-HD";
            this.btnDangKiemTraTheThuc.Name = "btnDangKiemTraTheThuc";
            this.btnDangKiemTraTheThuc.ScreenTip = "Kiểm tra lỗi thể thức Đảng theo Hướng dẫn 05-HD/VPTW (27/5/2026)";
            this.btnDangKiemTraTheThuc.ShowImage = true;
            this.btnDangKiemTraTheThuc.SuperTip = "Quét lỗi khổ A4, lề, số trang, ĐẢNG CỘNG SẢN VIỆT NAM, dấu *, số <10 có số 0, QĐ " +
    "thống nhất, dấu -----, Căn cứ (- ... .), Nơi nhận (;) và giãn dòng 18-22pt.";
            this.btnDangKiemTraTheThuc.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangKiemTraTheThuc_Click);
            // 
            // btnDangCaiDat
            // 
            this.btnDangCaiDat.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangCaiDat.Label = "Cấu hình Đảng";
            this.btnDangCaiDat.Name = "btnDangCaiDat";
            this.btnDangCaiDat.ScreenTip = "Cấu hình tổ chức Đảng & thông số 05-HD/VPTW";
            this.btnDangCaiDat.ShowImage = true;
            this.btnDangCaiDat.SuperTip = "Quản lý đơn vị khối Đảng (Chi bộ/Đảng ủy), xem trước trang A4 Đảng, lề/giãn dòng " +
    "05-HD và sao lưu cấu hình.";
            this.btnDangCaiDat.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangCaiDat_Click);
            // 
            // RibbonVanBan
            // 
            this.Name = "RibbonVanBan";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.tab1);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon1_Load);
            this.tab1.ResumeLayout(false);
            this.tab1.PerformLayout();
            this.group1.ResumeLayout(false);
            this.group1.PerformLayout();
            this.groupPageLayout.ResumeLayout(false);
            this.groupPageLayout.PerformLayout();
            this.grpDangChuanHoa.ResumeLayout(false);
            this.grpDangChuanHoa.PerformLayout();
            this.ResumeLayout(false);
        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonSplitButton sbtnChuanHoaND30;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaDoanVan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDanhSoTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaBang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChenQuocHieu;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChenChuKyNoiNhan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChenChuKyGiaoVien;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKiemTraTheThuc;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCaiDat;

        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupPageLayout;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnLatTrangDung;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnLatTrangNgang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTachTrangMoi;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTachSection;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCongCuChu;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKiemTraChinhTa;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCapNhat;

        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpDangChuanHoa;
        internal Microsoft.Office.Tools.Ribbon.RibbonSplitButton sbtnChuanHoaDang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChuanHoaTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChuanHoaDoanVan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangDanhSoTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChuanHoaBang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChenTieuDe;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChenChuKyNoiNhan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangKiemTraTheThuc;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangCaiDat;
    }

    partial class ThisRibbonCollection
    {
        internal RibbonVanBan RibbonVanBan
        {
            get { return this.GetRibbon<RibbonVanBan>(); }
        }
    }
}
