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

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.tab1 = this.Factory.CreateRibbonTab();
            this.group1 = this.Factory.CreateRibbonGroup();
            this.btnChuanHoaTatCa = this.Factory.CreateRibbonButton();
            this.btnChuanHoaTrang = this.Factory.CreateRibbonButton();
            this.btnChuanHoaDoanVan = this.Factory.CreateRibbonButton();
            this.btnDanhSoTrang = this.Factory.CreateRibbonButton();
            this.btnChuanHoaBang = this.Factory.CreateRibbonButton();
            this.groupPageLayout = this.Factory.CreateRibbonGroup();
            this.btnLatTrangDung = this.Factory.CreateRibbonButton();
            this.btnLatTrangNgang = this.Factory.CreateRibbonButton();
            this.btnTachTrangMoi = this.Factory.CreateRibbonButton();
            this.btnTachSection = this.Factory.CreateRibbonButton();
            this.group2 = this.Factory.CreateRibbonGroup();
            this.btnChenQuocHieu = this.Factory.CreateRibbonButton();
            this.btnChenChuKyNoiNhan = this.Factory.CreateRibbonButton();
            this.btnChenChuKyGiaoVien = this.Factory.CreateRibbonButton();
            this.btnCongCuChu = this.Factory.CreateRibbonButton();
            this.group3 = this.Factory.CreateRibbonGroup();
            this.btnKiemTraChinhTa = this.Factory.CreateRibbonButton();
            this.btnKiemTraTheThuc = this.Factory.CreateRibbonButton();
            this.btnCaiDat = this.Factory.CreateRibbonButton();
            this.btnCapNhat = this.Factory.CreateRibbonButton();
            this.tabDang = this.Factory.CreateRibbonTab();
            this.grpDangChuanHoa = this.Factory.CreateRibbonGroup();
            this.btnDangChuanHoaTatCa = this.Factory.CreateRibbonButton();
            this.btnDangChuanHoaTrang = this.Factory.CreateRibbonButton();
            this.btnDangChuanHoaDoanVan = this.Factory.CreateRibbonButton();
            this.btnDangDanhSoTrang = this.Factory.CreateRibbonButton();
            this.btnDangChuanHoaBang = this.Factory.CreateRibbonButton();
            this.grpDangPageLayout = this.Factory.CreateRibbonGroup();
            this.btnDangLatTrangDung = this.Factory.CreateRibbonButton();
            this.btnDangLatTrangNgang = this.Factory.CreateRibbonButton();
            this.btnDangTachTrangMoi = this.Factory.CreateRibbonButton();
            this.btnDangTachSection = this.Factory.CreateRibbonButton();
            this.grpDangBieuMau = this.Factory.CreateRibbonGroup();
            this.btnDangChenTieuDe = this.Factory.CreateRibbonButton();
            this.btnDangChenChuKyNoiNhan = this.Factory.CreateRibbonButton();
            this.btnDangCongCuChu = this.Factory.CreateRibbonButton();
            this.grpDangKiemTra = this.Factory.CreateRibbonGroup();
            this.btnDangKiemTraChinhTa = this.Factory.CreateRibbonButton();
            this.btnDangKiemTraTheThuc = this.Factory.CreateRibbonButton();
            this.btnDangCaiDat = this.Factory.CreateRibbonButton();
            this.btnDangCapNhat = this.Factory.CreateRibbonButton();
            this.tab1.SuspendLayout();
            this.group1.SuspendLayout();
            this.groupPageLayout.SuspendLayout();
            this.group2.SuspendLayout();
            this.group3.SuspendLayout();
            this.tabDang.SuspendLayout();
            this.grpDangChuanHoa.SuspendLayout();
            this.grpDangPageLayout.SuspendLayout();
            this.grpDangBieuMau.SuspendLayout();
            this.grpDangKiemTra.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.Groups.Add(this.group1);
            this.tab1.Groups.Add(this.groupPageLayout);
            this.tab1.Groups.Add(this.group2);
            this.tab1.Groups.Add(this.group3);
            this.tab1.Label = "Thể thức NĐ 30";
            this.tab1.Name = "tab1";
            // 
            // group1
            // 
            this.group1.Items.Add(this.btnChuanHoaTatCa);
            this.group1.Items.Add(this.btnChuanHoaTrang);
            this.group1.Items.Add(this.btnChuanHoaDoanVan);
            this.group1.Items.Add(this.btnDanhSoTrang);
            this.group1.Items.Add(this.btnChuanHoaBang);
            this.group1.Label = "Chuẩn hóa NĐ 30";
            this.group1.Name = "group1";
            // 
            // btnChuanHoaTatCa
            // 
            this.btnChuanHoaTatCa.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnChuanHoaTatCa.Label = "Chuẩn hóa toàn bộ";
            this.btnChuanHoaTatCa.Name = "btnChuanHoaTatCa";
            this.btnChuanHoaTatCa.ScreenTip = "Chuẩn hóa toàn bộ văn bản theo Nghị định 30/2020/NĐ-CP";
            this.btnChuanHoaTatCa.ShowImage = true;
            this.btnChuanHoaTatCa.SuperTip = "Dọn phông TCVN3/VNI, khoảng trắng thừa, chuẩn hóa khổ A4, bảng, đoạn văn, số tran" +
    "g và rà soát thể thức NĐ 30 trong 1 bước Undo.";
            this.btnChuanHoaTatCa.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaTatCa_Click);
            // 
            // btnChuanHoaTrang
            // 
            this.btnChuanHoaTrang.Label = "Khổ A4 && Lề";
            this.btnChuanHoaTrang.Name = "btnChuanHoaTrang";
            this.btnChuanHoaTrang.ScreenTip = "Chuẩn hóa khổ A4 & lề trang NĐ 30";
            this.btnChuanHoaTrang.ShowImage = true;
            this.btnChuanHoaTrang.SuperTip = "Đặt khổ giấy A4 và lề chuẩn Nghị định 30 cho tất cả Section (giữ trang ngang nếu " +
    "có).";
            this.btnChuanHoaTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaTrang_Click);
            // 
            // btnChuanHoaDoanVan
            // 
            this.btnChuanHoaDoanVan.Label = "Đoạn văn";
            this.btnChuanHoaDoanVan.Name = "btnChuanHoaDoanVan";
            this.btnChuanHoaDoanVan.ScreenTip = "Chuẩn hóa đoạn văn nội dung (NĐ 30)";
            this.btnChuanHoaDoanVan.ShowImage = true;
            this.btnChuanHoaDoanVan.SuperTip = "Đặt Times New Roman 13-14pt, căn đều, thụt đầu dòng 1.27cm, giãn dòng 1.0-1.5 lin" +
    "es và bảo vệ bảng, tiêu đề, Kính gửi, Nơi nhận.";
            this.btnChuanHoaDoanVan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaDoanVan_Click);
            // 
            // btnDanhSoTrang
            // 
            this.btnDanhSoTrang.Label = "Số trang";
            this.btnDanhSoTrang.Name = "btnDanhSoTrang";
            this.btnDanhSoTrang.ScreenTip = "Tùy chọn & Đánh số trang (5 lựa chọn)";
            this.btnDanhSoTrang.ShowImage = true;
            this.btnDanhSoTrang.SuperTip = "Mở hộp thoại chọn 5 kiểu đánh số trang (Giữa trên chuẩn NĐ 30, Phải trên, Giữa dư" +
    "ới, Phải dưới, hoặc Gỡ số trang), ẩn trang đầu & số bắt đầu.";
            this.btnDanhSoTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDanhSoTrang_Click);
            // 
            // btnChuanHoaBang
            // 
            this.btnChuanHoaBang.Label = "Bảng biểu";
            this.btnChuanHoaBang.Name = "btnChuanHoaBang";
            this.btnChuanHoaBang.ScreenTip = "Chuẩn hóa bảng biểu dữ liệu (NĐ 30)";
            this.btnChuanHoaBang.ShowImage = true;
            this.btnChuanHoaBang.SuperTip = "Căn vừa bề rộng trang, viền đơn đen, lặp dòng tiêu đề khi sang trang và giữ nguyê" +
    "n bảng Quốc hiệu/Ký tên.";
            this.btnChuanHoaBang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaBang_Click);
            // 
            // groupPageLayout
            // 
            this.groupPageLayout.Items.Add(this.btnLatTrangDung);
            this.groupPageLayout.Items.Add(this.btnLatTrangNgang);
            this.groupPageLayout.Items.Add(this.btnTachTrangMoi);
            this.groupPageLayout.Items.Add(this.btnTachSection);
            this.groupPageLayout.Label = "Tách && Lật trang";
            this.groupPageLayout.Name = "groupPageLayout";
            // 
            // btnLatTrangDung
            // 
            this.btnLatTrangDung.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnLatTrangDung.Label = "Lật trang Đứng";
            this.btnLatTrangDung.Name = "btnLatTrangDung";
            this.btnLatTrangDung.ScreenTip = "Lật RIÊNG trang tại con trỏ sang Đứng (lề NĐ 30)";
            this.btnLatTrangDung.ShowImage = true;
            this.btnLatTrangDung.SuperTip = "Chỉ lật đúng trang (hoặc bảng/vùng chọn) tại vị trí con trỏ sang Trang Đứng chuẩn" +
    " NĐ 30.";
            this.btnLatTrangDung.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnLatTrangDung_Click);
            // 
            // btnLatTrangNgang
            // 
            this.btnLatTrangNgang.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnLatTrangNgang.Label = "Lật trang Ngang";
            this.btnLatTrangNgang.Name = "btnLatTrangNgang";
            this.btnLatTrangNgang.ScreenTip = "Lật RIÊNG trang tại con trỏ sang Ngang (lề NĐ 30)";
            this.btnLatTrangNgang.ShowImage = true;
            this.btnLatTrangNgang.SuperTip = "Chỉ lật đúng trang (hoặc bảng/vùng chọn) tại vị trí con trỏ sang Trang Ngang, tự " +
    "căn lại bảng theo lề NĐ 30.";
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
            // group2
            // 
            this.group2.Items.Add(this.btnChenQuocHieu);
            this.group2.Items.Add(this.btnChenChuKyNoiNhan);
            this.group2.Items.Add(this.btnChenChuKyGiaoVien);
            this.group2.Items.Add(this.btnCongCuChu);
            this.group2.Label = "Biểu mẫu NĐ 30 && Chữ";
            this.group2.Name = "group2";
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
            // group3
            // 
            this.group3.Items.Add(this.btnKiemTraChinhTa);
            this.group3.Items.Add(this.btnKiemTraTheThuc);
            this.group3.Items.Add(this.btnCaiDat);
            this.group3.Items.Add(this.btnCapNhat);
            this.group3.Label = "Kiểm tra && Cài đặt";
            this.group3.Name = "group3";
            // 
            // btnKiemTraChinhTa
            // 
            this.btnKiemTraChinhTa.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnKiemTraChinhTa.Label = "Chính tả TV";
            this.btnKiemTraChinhTa.Name = "btnKiemTraChinhTa";
            this.btnKiemTraChinhTa.ScreenTip = "Kiểm lỗi chính tả tiếng Việt & Viết hoa NĐ 30";
            this.btnKiemTraChinhTa.ShowImage = true;
            this.btnKiemTraChinhTa.SuperTip = "Quét lỗi âm tiết tiếng Việt, từ dính chữ, Unicode NFC, dấu câu và viết hoa theo P" +
    "hụ lục II NĐ 30.";
            this.btnKiemTraChinhTa.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnKiemTraChinhTa_Click);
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
            // tabDang
            // 
            this.tabDang.Groups.Add(this.grpDangChuanHoa);
            this.tabDang.Groups.Add(this.grpDangPageLayout);
            this.tabDang.Groups.Add(this.grpDangBieuMau);
            this.tabDang.Groups.Add(this.grpDangKiemTra);
            this.tabDang.Label = "Thể thức Đảng (05-HD)";
            this.tabDang.Name = "tabDang";
            // 
            // grpDangChuanHoa
            // 
            this.grpDangChuanHoa.Items.Add(this.btnDangChuanHoaTatCa);
            this.grpDangChuanHoa.Items.Add(this.btnDangChuanHoaTrang);
            this.grpDangChuanHoa.Items.Add(this.btnDangChuanHoaDoanVan);
            this.grpDangChuanHoa.Items.Add(this.btnDangDanhSoTrang);
            this.grpDangChuanHoa.Items.Add(this.btnDangChuanHoaBang);
            this.grpDangChuanHoa.Label = "Chuẩn hóa Đảng 05-HD";
            this.grpDangChuanHoa.Name = "grpDangChuanHoa";
            // 
            // btnDangChuanHoaTatCa
            // 
            this.btnDangChuanHoaTatCa.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangChuanHoaTatCa.Label = "Chuẩn hóa toàn bộ";
            this.btnDangChuanHoaTatCa.Name = "btnDangChuanHoaTatCa";
            this.btnDangChuanHoaTatCa.ScreenTip = "Chuẩn hóa toàn bộ văn bản Đảng (Hướng dẫn 05-HD/VPTW - 27/5/2026)";
            this.btnDangChuanHoaTatCa.ShowImage = true;
            this.btnDangChuanHoaTatCa.SuperTip = "Dọn phông cũ, khoảng trắng, chuẩn hóa A4, bảng, đoạn văn (14-15pt, thụt 10mm, giã" +
    "n 18-22pt), số trang và rà soát chuẩn 05-HD/VPTW.";
            this.btnDangChuanHoaTatCa.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChuanHoaTatCa_Click);
            // 
            // btnDangChuanHoaTrang
            // 
            this.btnDangChuanHoaTrang.Label = "Khổ A4 && Lề";
            this.btnDangChuanHoaTrang.Name = "btnDangChuanHoaTrang";
            this.btnDangChuanHoaTrang.ScreenTip = "Chuẩn hóa khổ A4 & lề văn bản Đảng (05-HD/VPTW)";
            this.btnDangChuanHoaTrang.ShowImage = true;
            this.btnDangChuanHoaTrang.SuperTip = "Đặt khổ A4 và lề chuẩn Đảng (Trên 20, Dưới 20, Trái 30, Phải 15 mm; hỗ trợ lề đối" +
    " xứng in 2 mặt).";
            this.btnDangChuanHoaTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChuanHoaTrang_Click);
            // 
            // btnDangChuanHoaDoanVan
            // 
            this.btnDangChuanHoaDoanVan.Label = "Đoạn văn";
            this.btnDangChuanHoaDoanVan.Name = "btnDangChuanHoaDoanVan";
            this.btnDangChuanHoaDoanVan.ScreenTip = "Chuẩn hóa đoạn văn nội dung văn bản Đảng (05-HD/VPTW)";
            this.btnDangChuanHoaDoanVan.ShowImage = true;
            this.btnDangChuanHoaDoanVan.SuperTip = "Đặt Times New Roman 14-15pt, thụt đầu dòng 10mm (1.0cm), giãn dòng cố định 18-22p" +
    "t, bảo vệ Kính gửi, Kính trình, Nơi nhận (gạch chân), *, -----.";
            this.btnDangChuanHoaDoanVan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChuanHoaDoanVan_Click);
            // 
            // btnDangDanhSoTrang
            // 
            this.btnDangDanhSoTrang.Label = "Số trang";
            this.btnDangDanhSoTrang.Name = "btnDangDanhSoTrang";
            this.btnDangDanhSoTrang.ScreenTip = "Tùy chọn & Đánh số trang Đảng (5 lựa chọn)";
            this.btnDangDanhSoTrang.ShowImage = true;
            this.btnDangDanhSoTrang.SuperTip = "Mở hộp thoại chọn 5 kiểu đánh số trang (Giữa trên chuẩn 05-HD, Phải trên, Giữa dư" +
    "ới, Phải dưới, hoặc Gỡ số trang), ẩn trang đầu & số bắt đầu.";
            this.btnDangDanhSoTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangDanhSoTrang_Click);
            // 
            // btnDangChuanHoaBang
            // 
            this.btnDangChuanHoaBang.Label = "Bảng biểu";
            this.btnDangChuanHoaBang.Name = "btnDangChuanHoaBang";
            this.btnDangChuanHoaBang.ScreenTip = "Chuẩn hóa bảng biểu văn bản Đảng";
            this.btnDangChuanHoaBang.ShowImage = true;
            this.btnDangChuanHoaBang.SuperTip = "Căn vừa bề rộng trang, viền đơn đen, lặp dòng tiêu đề và giữ nguyên bảng ĐẢNG CỘN" +
    "G SẢN VIỆT NAM / Ký tên.";
            this.btnDangChuanHoaBang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChuanHoaBang_Click);
            // 
            // grpDangPageLayout
            // 
            this.grpDangPageLayout.Items.Add(this.btnDangLatTrangDung);
            this.grpDangPageLayout.Items.Add(this.btnDangLatTrangNgang);
            this.grpDangPageLayout.Items.Add(this.btnDangTachTrangMoi);
            this.grpDangPageLayout.Items.Add(this.btnDangTachSection);
            this.grpDangPageLayout.Label = "Tách && Lật trang";
            this.grpDangPageLayout.Name = "grpDangPageLayout";
            // 
            // btnDangLatTrangDung
            // 
            this.btnDangLatTrangDung.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangLatTrangDung.Label = "Lật trang Đứng";
            this.btnDangLatTrangDung.Name = "btnDangLatTrangDung";
            this.btnDangLatTrangDung.ScreenTip = "Lật RIÊNG trang tại con trỏ sang Đứng (lề Đảng)";
            this.btnDangLatTrangDung.ShowImage = true;
            this.btnDangLatTrangDung.SuperTip = "Chỉ lật đúng trang/bảng/vùng chọn tại con trỏ sang Trang Đứng theo lề văn bản Đản" +
    "g.";
            this.btnDangLatTrangDung.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangLatTrangDung_Click);
            // 
            // btnDangLatTrangNgang
            // 
            this.btnDangLatTrangNgang.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangLatTrangNgang.Label = "Lật trang Ngang";
            this.btnDangLatTrangNgang.Name = "btnDangLatTrangNgang";
            this.btnDangLatTrangNgang.ScreenTip = "Lật RIÊNG trang tại con trỏ sang Ngang (lề Đảng)";
            this.btnDangLatTrangNgang.ShowImage = true;
            this.btnDangLatTrangNgang.SuperTip = "Chỉ lật đúng trang/bảng/vùng chọn tại con trỏ sang Trang Ngang và tự căn lại bảng" +
    " theo lề văn bản Đảng.";
            this.btnDangLatTrangNgang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangLatTrangNgang_Click);
            // 
            // btnDangTachTrangMoi
            // 
            this.btnDangTachTrangMoi.Label = "Ngắt trang";
            this.btnDangTachTrangMoi.Name = "btnDangTachTrangMoi";
            this.btnDangTachTrangMoi.ScreenTip = "Chèn ngắt trang (Page Break)";
            this.btnDangTachTrangMoi.ShowImage = true;
            this.btnDangTachTrangMoi.SuperTip = "Đẩy nội dung sau con trỏ sang trang mới (tự thoát khỏi bảng nếu đang ở trong bảng" +
    ").";
            this.btnDangTachTrangMoi.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTachTrangMoi_Click);
            // 
            // btnDangTachSection
            // 
            this.btnDangTachSection.Label = "Tách Section";
            this.btnDangTachSection.Name = "btnDangTachSection";
            this.btnDangTachSection.ScreenTip = "Tách Section sang trang mới (Next Page)";
            this.btnDangTachSection.ShowImage = true;
            this.btnDangTachSection.SuperTip = "Tách thành Section mới ở trang kế tiếp và bảo toàn đánh số trang liên tục.";
            this.btnDangTachSection.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangTachSection_Click);
            // 
            // grpDangBieuMau
            // 
            this.grpDangBieuMau.Items.Add(this.btnDangChenTieuDe);
            this.grpDangBieuMau.Items.Add(this.btnDangChenChuKyNoiNhan);
            this.grpDangBieuMau.Items.Add(this.btnDangCongCuChu);
            this.grpDangBieuMau.Label = "Biểu mẫu Đảng && Chữ";
            this.grpDangBieuMau.Name = "grpDangBieuMau";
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
            this.btnDangChenChuKyNoiNhan.SuperTip = "Chèn khối Nơi nhận (14pt đứng gạch chân, kết thúc \';\', - Lưu ... .) và Quyền hạn/" +
    "Chức vụ/Họ tên chuẩn 05-HD/VPTW.";
            this.btnDangChenChuKyNoiNhan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangChenChuKyNoiNhan_Click);
            // 
            // btnDangCongCuChu
            // 
            this.btnDangCongCuChu.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangCongCuChu.Label = "Chữ Việt && Số";
            this.btnDangCongCuChu.Name = "btnDangCongCuChu";
            this.btnDangCongCuChu.ScreenTip = "Chuyển mã TCVN3/VNI, Hoa/thường & Đọc số";
            this.btnDangCongCuChu.ShowImage = true;
            this.btnDangCongCuChu.SuperTip = "Chuyển đổi font TCVN3/VNI sang Unicode giữ nguyên định dạng, đổi HOA/thường và đọ" +
    "c số thành chữ tiếng Việt.";
            this.btnDangCongCuChu.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCongCuChu_Click);
            // 
            // grpDangKiemTra
            // 
            this.grpDangKiemTra.Items.Add(this.btnDangKiemTraChinhTa);
            this.grpDangKiemTra.Items.Add(this.btnDangKiemTraTheThuc);
            this.grpDangKiemTra.Items.Add(this.btnDangCaiDat);
            this.grpDangKiemTra.Items.Add(this.btnDangCapNhat);
            this.grpDangKiemTra.Label = "Kiểm tra && Cài đặt";
            this.grpDangKiemTra.Name = "grpDangKiemTra";
            // 
            // btnDangKiemTraChinhTa
            // 
            this.btnDangKiemTraChinhTa.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangKiemTraChinhTa.Label = "Chính tả TV";
            this.btnDangKiemTraChinhTa.Name = "btnDangKiemTraChinhTa";
            this.btnDangKiemTraChinhTa.ScreenTip = "Kiểm lỗi chính tả tiếng Việt & Viết hoa Đảng";
            this.btnDangKiemTraChinhTa.ShowImage = true;
            this.btnDangKiemTraChinhTa.SuperTip = "Quét lỗi âm tiết tiếng Việt, từ dính chữ, Unicode NFC, dấu câu và viết hoa tên cơ" +
    " quan/tổ chức Đảng.";
            this.btnDangKiemTraChinhTa.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDangKiemTraChinhTa_Click);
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
            // btnDangCapNhat
            // 
            this.btnDangCapNhat.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnDangCapNhat.Label = "Cập nhật";
            this.btnDangCapNhat.Name = "btnDangCapNhat";
            this.btnDangCapNhat.ScreenTip = "Kiểm tra & Cập nhật Add-in";
            this.btnDangCapNhat.ShowImage = true;
            this.btnDangCapNhat.SuperTip = "Tự động kiểm tra, chuyển biểu tượng đám mây khi có phiên bản nâng cấp mới và hỗ t" +
    "rợ tải về cài đặt tự động.";
            this.btnDangCapNhat.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCapNhat_Click);
            // 
            // RibbonVanBan
            // 
            this.Name = "RibbonVanBan";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.tab1);
            this.Tabs.Add(this.tabDang);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon1_Load);
            this.tab1.ResumeLayout(false);
            this.tab1.PerformLayout();
            this.group1.ResumeLayout(false);
            this.group1.PerformLayout();
            this.groupPageLayout.ResumeLayout(false);
            this.groupPageLayout.PerformLayout();
            this.group2.ResumeLayout(false);
            this.group2.PerformLayout();
            this.group3.ResumeLayout(false);
            this.group3.PerformLayout();
            this.tabDang.ResumeLayout(false);
            this.tabDang.PerformLayout();
            this.grpDangChuanHoa.ResumeLayout(false);
            this.grpDangChuanHoa.PerformLayout();
            this.grpDangPageLayout.ResumeLayout(false);
            this.grpDangPageLayout.PerformLayout();
            this.grpDangBieuMau.ResumeLayout(false);
            this.grpDangBieuMau.PerformLayout();
            this.grpDangKiemTra.ResumeLayout(false);
            this.grpDangKiemTra.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupPageLayout;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group2;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group3;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaTatCa;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaDoanVan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDanhSoTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaBang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnLatTrangDung;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnLatTrangNgang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTachTrangMoi;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTachSection;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChenQuocHieu;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChenChuKyNoiNhan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChenChuKyGiaoVien;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCongCuChu;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKiemTraChinhTa;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKiemTraTheThuc;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCaiDat;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCapNhat;

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tabDang;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpDangChuanHoa;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpDangPageLayout;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpDangBieuMau;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grpDangKiemTra;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChuanHoaTatCa;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChuanHoaTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChuanHoaDoanVan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangDanhSoTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChuanHoaBang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangLatTrangDung;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangLatTrangNgang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangTachTrangMoi;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangTachSection;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChenTieuDe;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangChenChuKyNoiNhan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangCongCuChu;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangKiemTraChinhTa;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangKiemTraTheThuc;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangCaiDat;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDangCapNhat;
    }

    partial class ThisRibbonCollection
    {
        internal RibbonVanBan RibbonVanBan
        {
            get { return this.GetRibbon<RibbonVanBan>(); }
        }
    }
}