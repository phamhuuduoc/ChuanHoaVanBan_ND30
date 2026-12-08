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
            this.group2 = this.Factory.CreateRibbonGroup();
            this.btnChenQuocHieu = this.Factory.CreateRibbonButton();
            this.btnChenChuKyNoiNhan = this.Factory.CreateRibbonButton();
            this.group3 = this.Factory.CreateRibbonGroup();
            this.btnKiemTraTheThuc = this.Factory.CreateRibbonButton();
            this.btnCaiDat = this.Factory.CreateRibbonButton();
            this.tab1.SuspendLayout();
            this.group1.SuspendLayout();
            this.group2.SuspendLayout();
            this.group3.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.Groups.Add(this.group1);
            this.tab1.Groups.Add(this.group2);
            this.tab1.Groups.Add(this.group3);
            this.tab1.Label = "Soạn thảo NĐ 30";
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
            this.btnChuanHoaTatCa.OfficeImageId = "ReviewAcceptChange";
            this.btnChuanHoaTatCa.ScreenTip = "Chuẩn hóa toàn bộ văn bản theo NĐ 30";
            this.btnChuanHoaTatCa.ShowImage = true;
            this.btnChuanHoaTatCa.SuperTip = "Chuẩn hóa khổ A4, lề trang, đoạn văn nội dung (bảo vệ Quốc hiệu/Nơi nhận/bảng) và" +
    " đánh số trang trong 1 bước Undo.";
            this.btnChuanHoaTatCa.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaTatCa_Click);
            // 
            // btnChuanHoaTrang
            // 
            this.btnChuanHoaTrang.Label = "Khổ A4 && Lề";
            this.btnChuanHoaTrang.Name = "btnChuanHoaTrang";
            this.btnChuanHoaTrang.OfficeImageId = "PageSetupPageDialog";
            this.btnChuanHoaTrang.ScreenTip = "Chuẩn hóa khổ A4 & lề trang";
            this.btnChuanHoaTrang.ShowImage = true;
            this.btnChuanHoaTrang.SuperTip = "Đặt khổ giấy A4, Trên 20mm, Dưới 20mm, Trái 30mm, Phải 15mm cho tất cả Section (g" +
    "iữ trang ngang nếu có).";
            this.btnChuanHoaTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaTrang_Click);
            // 
            // btnChuanHoaDoanVan
            // 
            this.btnChuanHoaDoanVan.Label = "Đoạn văn";
            this.btnChuanHoaDoanVan.Name = "btnChuanHoaDoanVan";
            this.btnChuanHoaDoanVan.OfficeImageId = "AlignJustify";
            this.btnChuanHoaDoanVan.ScreenTip = "Chuẩn hóa đoạn văn nội dung";
            this.btnChuanHoaDoanVan.ShowImage = true;
            this.btnChuanHoaDoanVan.SuperTip = "Đặt Times New Roman, căn đều, thụt đầu dòng 1.27cm, giãn dòng chuẩn và tự động bả" +
    "o vệ bảng, tiêu đề, Kính gửi, Nơi nhận.";
            this.btnChuanHoaDoanVan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaDoanVan_Click);
            // 
            // btnDanhSoTrang
            // 
            this.btnDanhSoTrang.Label = "Số trang";
            this.btnDanhSoTrang.Name = "btnDanhSoTrang";
            this.btnDanhSoTrang.OfficeImageId = "HeaderFooterPageNumberInsert";
            this.btnDanhSoTrang.ScreenTip = "Đánh số trang chuẩn NĐ 30";
            this.btnDanhSoTrang.ShowImage = true;
            this.btnDanhSoTrang.SuperTip = "Đánh số Ả Rập đứng giữa lề trên, ẩn trang đầu, nối liên tục các Section và dọn số" +
    " trang cũ ở Footer.";
            this.btnDanhSoTrang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDanhSoTrang_Click);
            // 
            // btnChuanHoaBang
            // 
            this.btnChuanHoaBang.Label = "Bảng biểu";
            this.btnChuanHoaBang.Name = "btnChuanHoaBang";
            this.btnChuanHoaBang.OfficeImageId = "TableInsert";
            this.btnChuanHoaBang.ScreenTip = "Chuẩn hóa bảng biểu dữ liệu";
            this.btnChuanHoaBang.ShowImage = true;
            this.btnChuanHoaBang.SuperTip = "Căn vừa bề rộng trang, viền đơn đen, lặp dòng tiêu đề khi sang trang và giữ nguyê" +
    "n bảng bố cục Quốc hiệu/Ký tên.";
            this.btnChuanHoaBang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChuanHoaBang_Click);
            // 
            // group2
            // 
            this.group2.Items.Add(this.btnChenQuocHieu);
            this.group2.Items.Add(this.btnChenChuKyNoiNhan);
            this.group2.Label = "Chèn thể thức";
            this.group2.Name = "group2";
            // 
            // btnChenQuocHieu
            // 
            this.btnChenQuocHieu.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnChenQuocHieu.Label = "Quốc hiệu && Tiêu đề";
            this.btnChenQuocHieu.Name = "btnChenQuocHieu";
            this.btnChenQuocHieu.OfficeImageId = "TextBoxInsert";
            this.btnChenQuocHieu.ScreenTip = "Chèn Quốc hiệu, Tiêu ngữ & Loại văn bản";
            this.btnChenQuocHieu.ShowImage = true;
            this.btnChenQuocHieu.SuperTip = "Chọn loại văn bản theo Phụ lục III NĐ 30 và chèn Quốc hiệu, Tiêu ngữ, Cơ quan có " +
    "đường kẻ ngang chuẩn.";
            this.btnChenQuocHieu.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChenQuocHieu_Click);
            // 
            // btnChenChuKyNoiNhan
            // 
            this.btnChenChuKyNoiNhan.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnChenChuKyNoiNhan.Label = "Ký tên && Nơi nhận";
            this.btnChenChuKyNoiNhan.Name = "btnChenChuKyNoiNhan";
            this.btnChenChuKyNoiNhan.OfficeImageId = "SignatureLineInsert";
            this.btnChenChuKyNoiNhan.ScreenTip = "Chèn khối Ký tên & Nơi nhận";
            this.btnChenChuKyNoiNhan.ShowImage = true;
            this.btnChenChuKyNoiNhan.SuperTip = "Chèn bảng 2 cột không viền chuẩn Ô 9b (Nơi nhận 12pt/11pt) và Ô 7a-c (Chức vụ, Họ" +
    " tên người ký).";
            this.btnChenChuKyNoiNhan.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnChenChuKyNoiNhan_Click);
            // 
            // group3
            // 
            this.group3.Items.Add(this.btnKiemTraTheThuc);
            this.group3.Items.Add(this.btnCaiDat);
            this.group3.Label = "Kiểm tra & Cài đặt";
            this.group3.Name = "group3";
            // 
            // btnKiemTraTheThuc
            // 
            this.btnKiemTraTheThuc.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnKiemTraTheThuc.Label = "Kiểm tra NĐ 30";
            this.btnKiemTraTheThuc.Name = "btnKiemTraTheThuc";
            this.btnKiemTraTheThuc.OfficeImageId = "SpellingAndGrammar";
            this.btnKiemTraTheThuc.ScreenTip = "Kiểm tra lỗi thể thức NĐ 30";
            this.btnKiemTraTheThuc.ShowImage = true;
            this.btnKiemTraTheThuc.SuperTip = "Quét và báo cáo lỗi khổ giấy, lề, phông chữ, màu chữ, số trang, Tiêu ngữ và cách " +
    "ghi ngày tháng.";
            this.btnKiemTraTheThuc.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnKiemTraTheThuc_Click);
            // 
            // btnCaiDat
            // 
            this.btnCaiDat.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnCaiDat.Label = "Cấu hình đơn vị";
            this.btnCaiDat.Name = "btnCaiDat";
            this.btnCaiDat.OfficeImageId = "FileProperties";
            this.btnCaiDat.ScreenTip = "Cấu hình đơn vị & thông số NĐ 30";
            this.btnCaiDat.ShowImage = true;
            this.btnCaiDat.SuperTip = "Thiết lập tên cơ quan chủ quản, cơ quan ban hành, viết tắt, địa danh, người ký và" +
    " bộ cỡ chữ 13/14 hay 12/13pt.";
            this.btnCaiDat.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCaiDat_Click);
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
            this.group2.ResumeLayout(false);
            this.group2.PerformLayout();
            this.group3.ResumeLayout(false);
            this.group3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group2;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group3;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaTatCa;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaDoanVan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDanhSoTrang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChuanHoaBang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChenQuocHieu;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnChenChuKyNoiNhan;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnKiemTraTheThuc;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCaiDat;
    }

    partial class ThisRibbonCollection
    {
        internal RibbonVanBan RibbonVanBan
        {
            get { return this.GetRibbon<RibbonVanBan>(); }
        }
    }
}