using BLL;
using DocumentFormat.OpenXml.Packaging;
using DTO;
using Microsoft.Office.Interop.Word;
using OpenXmlPowerTools;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using Application = System.Windows.Forms.Application;
using DataTable = System.Data.DataTable;
using ImageInfo = DTO.ImageInfo;
using Task = System.Threading.Tasks.Task;

namespace NganHangCauHoiThi.UserControls
{
    public partial class UC_ThemCauHoi : UserControl
    {
        public long idCauHoi = 0;
        public int IDCauHoiCellClick = 0;
        public int idKhoa = 0, soTinChi = 0;
        public string maMon = "", tenMon = "", maHocPhan = "";
        public long idMonHoc = 0;
        NhomQuyenBLL nhomQuyenBLL = new NhomQuyenBLL();
        private bool isBtnThemVisible = true, isBtnSuaVisible = true, isBtnXoaVisible = true;
        MonHocBLL monHocBLL = new MonHocBLL();
        KhoaBLL khoaBLL = new KhoaBLL();
        CauHoiBLL cauHoiBLL = new CauHoiBLL();
        NhomCauHoiBLL nhomCauHoiBLL = new NhomCauHoiBLL();
        System.Data.DataTable dtListCauHoi = new System.Data.DataTable();
        private List<CauHoiImport> danhSachCauHoiChuanBiLuu = new List<CauHoiImport>();

        public UC_ThemCauHoi()
        {
            InitializeComponent();
        }

        private void UC_CauHoi_Load(object sender, EventArgs e)
        {
            cbbKhoa.DisplayMember = "TenKhoa";
            cbbKhoa.ValueMember = "ID";
            cbbKhoa.DataSource = khoaBLL.LoadKhoa();

            if (idCauHoi > 0)
            {
                //Load cbb Ten Mon
                cbbTenMon.DisplayMember = "TenMon";
                cbbTenMon.ValueMember = "ID";
                // Lấy IDKhoa từ combobox 
                DateTime tungay = new DateTime(2000, 1, 1);
                DateTime denngay = DateTime.Now;

                cbbTenMon.DataSource = cauHoiBLL.LoadMonHocTheoDieuKien(0, null, null, null, 0, tungay, denngay);

                LoadCauHoi(idCauHoi);
            }
            else
            {
                //Reset lua chon combobox
                ResetComboboxSelected();
            }

            btnLuu.Enabled = false;
            btnHuy.Enabled = false;
            dtpTuNgay.Value = DateTime.Now;

            //Phan quyen nguoi dung 
            LoadQuyen(NguoiDung.MaNhomNguoiSuDung, this.Name);
        }

        private void LoadQuyen(string maNhomNguoiSuDung, string maForm)
        {
            // Lấy thông tin về quyền của người dùng
            System.Data.DataTable dtQuyen = nhomQuyenBLL.LoadNhomQuyenTheoDieuKien(maNhomNguoiSuDung, maForm);

            if (dtQuyen != null && dtQuyen.Rows.Count > 0)
            {
                // Lấy chuỗi quyền từ cột Quyen trong bảng TblNhomQuyen
                string quyen = dtQuyen.Rows[0]["Quyen"].ToString();

                if (quyen == "0")
                {
                    btnThem.Enabled = false;
                    btnSua.Enabled = false;
                    btnXoa.Enabled = false;
                    btnLuu.Enabled = false;
                    btnHuy.Enabled = false;
                    isBtnThemVisible = false;
                    isBtnSuaVisible = false;
                    isBtnXoaVisible = false;
                }
                else if (quyen != "4")
                {
                    if (!quyen.Contains("1"))
                    {
                        btnThem.Enabled = false;
                        isBtnThemVisible = false;
                    }
                    if (!quyen.Contains("2"))
                    {
                        btnSua.Enabled = false;
                        isBtnSuaVisible = false;
                    }
                    if (!quyen.Contains("3"))
                    {
                        btnXoa.Enabled = false;
                        isBtnXoaVisible = false;
                    }
                }
            }
        }

        private void ResetComboboxSelected()
        {
            cbbKhoa.SelectedIndex = -1;
            cbbTenMon.SelectedIndex = -1;
            cbbNhomCauHoi.SelectedIndex = -1;
            txtMaCauHoi.Text = string.Empty;
            txtFilePath.Text = string.Empty;
            webBrowser1.DocumentText = string.Empty;
            danhSachCauHoiChuanBiLuu.Clear();
        }

        // Hiển thị List tên môn học khi chọn Khoa 
        private void cbbKhoa_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                LoadComboboxTenMon();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void LoadComboboxTenMon()
        {
            cbbTenMon.DisplayMember = "TenMon";
            cbbTenMon.ValueMember = "ID";
            // Lấy IDKhoa từ combobox 
            int IDKhoa = 0;
            object value = cbbKhoa.SelectedValue;
            IDKhoa = Convert.ToInt32(value);

            DateTime tungay = new DateTime(2000, 1, 1);
            DateTime denngay = dtpTuNgay.Value;

            if (IDKhoa != 0)
            {
                // Load list môn học theo ID Khoa
                cbbTenMon.DataSource = cauHoiBLL.LoadMonHocTheoDieuKien(IDKhoa, maMon, tenMon, maHocPhan, soTinChi, tungay, denngay);
            }
        }


        private void cbbTenMon_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                // Lấy ID Mon hoc từ combobox Ten mon
                object value = cbbTenMon.SelectedValue;
                int IDMon = Convert.ToInt32(value);
                if (IDMon != 0)
                {
                    cbbNhomCauHoi.DisplayMember = "MaNhom";
                    cbbNhomCauHoi.ValueMember = "ID";
                    cbbNhomCauHoi.DataSource = nhomCauHoiBLL.LoadNhomCauHoiTheoMon(IDMon);

                }
                else
                {
                    cbbNhomCauHoi.Text = "";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void cbbNhomCauHoi_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        //Nhập câu hỏi file Word từ máy tính
        private void btnNhap_Click(object sender, EventArgs e)
        {
            try
            {
                OpenFileDialog fileDialog = new OpenFileDialog();
                fileDialog.Filter = "Word files (*.docx)|*.docx";

                if (fileDialog.ShowDialog() != DialogResult.OK)
                    return;

                string filePath = fileDialog.FileName;
                txtFilePath.Text = filePath;

                PreviewWordWithInterop(filePath);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void PreviewWordWithInterop(string filePath)
        {
            Microsoft.Office.Interop.Word.Application wordApp = null;
            Microsoft.Office.Interop.Word.Document doc = null;

            try
            {
                // 1. Tạo thư mục tạm để lưu file HTML
                string previewFolder = Path.Combine(System.Windows.Forms.Application.StartupPath, "PreviewHtml");
                if (Directory.Exists(previewFolder))
                {
                    // Xóa file cũ để dọn dẹp bộ nhớ
                    Directory.Delete(previewFolder, true);
                }
                Directory.CreateDirectory(previewFolder);

                string htmlPath = Path.Combine(previewFolder, "temp_preview.html");

                // 2. Khởi tạo Word Application
                wordApp = new Microsoft.Office.Interop.Word.Application
                {
                    Visible = false,
                    DisplayAlerts = WdAlertLevel.wdAlertsNone
                };

                object missing = Type.Missing;
                object fileName = filePath;
                object readOnly = true;

                // 3. Mở tài liệu Word
                doc = wordApp.Documents.Open(ref fileName, ref missing, ref readOnly);

                wordApp.DefaultWebOptions().Encoding = Microsoft.Office.Core.MsoEncoding.msoEncodingUTF8;
                doc.WebOptions.Encoding = Microsoft.Office.Core.MsoEncoding.msoEncodingUTF8;
                // 4. Lưu dưới dạng HTML Filtered (Loại bỏ các tag rác của Office nhưng giữ lại cấu hình công thức)
                // wdFormatFilteredHTML giúp file nhẹ hơn và WebBrowser dễ đọc hơn
                object outputFileName = htmlPath;
                object fileFormat = WdSaveFormat.wdFormatFilteredHTML;

                doc.SaveAs2(ref outputFileName, ref fileFormat);

                // 5. Đóng tài liệu ngay để giải phóng file
                doc.Close(WdSaveOptions.wdDoNotSaveChanges);
                wordApp.Quit();

                // 6. Hiển thị lên WebBrowser
                // Dùng Navigate thay vì DocumentText để WebBrowser tự load các file ảnh/css đi kèm
                webBrowser1.Navigate(htmlPath);
            }
            catch (Exception ex)
            {
                throw new Exception("Không thể chuyển đổi file Word bằng Interop: " + ex.Message);
            }
            finally
            {
                if (doc != null) Marshal.ReleaseComObject(doc);
                if (wordApp != null) Marshal.ReleaseComObject(wordApp);

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }



        public string ConvertWordToHtml(string filePath)
        {
            byte[] byteArray = File.ReadAllBytes(filePath);

            using (MemoryStream ms = new MemoryStream())
            {
                ms.Write(byteArray, 0, byteArray.Length);

                using (WordprocessingDocument doc = WordprocessingDocument.Open(ms, true))
                {
                    var settings = new HtmlConverterSettings()
                    {
                        PageTitle = "Converted Document",

                        ImageHandler = imageInfo =>
                        {
                            string base64 = null;

                            if (imageInfo.Bitmap != null)
                            {
                                using (var imgStream = new MemoryStream()) // ✅ đổi tên
                                {
                                    imageInfo.Bitmap.Save(imgStream, System.Drawing.Imaging.ImageFormat.Png);
                                    base64 = Convert.ToBase64String(imgStream.ToArray());
                                }
                            }

                            string imageSrc = base64 != null
                                ? $"data:image/png;base64,{base64}"
                                : "";

                            return new XElement(Xhtml.img,
                                new XAttribute(NoNamespace.src, imageSrc),
                                new XAttribute(NoNamespace.style,
                                    "max-width:150px;height:auto;display:block;margin:10px auto;"),
                                imageInfo.AltText != null
                                    ? new XAttribute(NoNamespace.alt, imageInfo.AltText)
                                    : null
                            );
                        }
                    };

                    XElement html = HtmlConverter.ConvertToHtml(doc, settings);

                    return html.ToString(SaveOptions.DisableFormatting);
                }
            }
        }
        private void btnLuu_Click(object sender, EventArgs e)
        {
            try
            {
                if (cbbKhoa.SelectedIndex == -1 || cbbTenMon.SelectedIndex == -1 || cbbNhomCauHoi.SelectedIndex == -1)
                {
                    MessageBox.Show("Vui lòng nhập đầy đủ thông tin.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                else
                {
                    object value = cbbTenMon.SelectedValue;
                    int IDMon = Convert.ToInt32(value);
                    string NhomCauHoi = cbbNhomCauHoi.Text;
                    string FilePath = txtFilePath.Text;

                    string tempHtmlPath = Path.Combine(Application.StartupPath, "PreviewHtml", "temp_preview.html");

                    if (!File.Exists(tempHtmlPath))
                    {
                        MessageBox.Show("Vui lòng nhập file trước khi lưu!");
                        return;
                    }

                    SaveFileFromPreview(NhomCauHoi, IDMon, tempHtmlPath);


                    SetButtonStatus("Save");
                    txtMaCauHoi.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }

        private void SaveFileFromPreview(string NhomCauHoi, int IDMonHoc, string tempHtmlPath)
        {
            try
            {
                // Kiểm tra xem có câu hỏi nào được chọn không
                if (danhSachCauHoiChuanBiLuu.Count == 0)
                {
                    MessageBox.Show("Vui lòng chạy kiểm tra AI (bấm nút Thêm) và chọn ít nhất một câu hỏi trước khi lưu.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Lưu chỉ các câu hỏi được chọn
                int savedCount = 0;
                foreach (var q in danhSachCauHoiChuanBiLuu)
                {
                    cauHoiBLL.ThaoTacCauHoi_StoreV2(
                        q,
                        IDMonHoc,
                        NhomCauHoi,
                        txtFilePath.Text, // Đường dẫn file gốc
                        NguoiDung.UserName);
                    savedCount++;
                }

                // Dọn dẹp: Xóa thư mục PreviewHtml sau khi hoàn tất
                string previewFolder = Path.GetDirectoryName(tempHtmlPath);
                if (Directory.Exists(previewFolder))
                {
                    // Cần đóng WebBrowser hoặc điều hướng nó đi chỗ khác để không bị chiếm quyền file
                    webBrowser1.Navigate("about:blank");
                    Directory.Delete(previewFolder, true);
                }

                MessageBox.Show($"Import thành công: {savedCount} câu hỏi");
                danhSachCauHoiChuanBiLuu.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi lưu: " + ex.Message);
            }
        }

        public static CauHoiImport ProcessHtmlAndMoveImages(string htmlFilePath, string targetImageFolder)
        {
            string htmlContent = "";
            using (StreamReader reader = new StreamReader(htmlFilePath, System.Text.Encoding.GetEncoding("utf-8"), true))
            {
                htmlContent = reader.ReadToEnd();
            }

            byte[] utf8Bytes = System.Text.Encoding.UTF8.GetBytes(htmlContent);
            htmlContent = System.Text.Encoding.UTF8.GetString(utf8Bytes);

            string sourceFolder = Path.GetDirectoryName(htmlFilePath);

            // Thư mục chứa ảnh do Word tạo ra (thường là tên_file_files)
            string wordImageDir = Path.Combine(sourceFolder, Path.GetFileNameWithoutExtension(htmlFilePath) + "_files");

            // Dùng HtmlAgilityPack hoặc Regex để tìm ảnh. Ở đây dùng Regex cho giống code của bạn:
            MatchCollection matches = Regex.Matches(htmlContent, @"<img[^>]+src=""([^""]+)""[^>]*>", RegexOptions.IgnoreCase);

            List<ImageInfo> extractedImages = new List<ImageInfo>();

            foreach (Match match in matches)
            {
                string oldSrc = match.Groups[1].Value; // Đường dẫn ảnh hiện tại (tương đối)
                string oldFullPath = Path.Combine(sourceFolder, oldSrc.Replace("/", "\\"));

                if (File.Exists(oldFullPath))
                {
                    // Tạo tên mới cho ảnh
                    string extension = Path.GetExtension(oldFullPath);
                    string newImageName = $"img_{Guid.NewGuid().ToString().Substring(0, 8)}{extension}";
                    string newFullPath = Path.Combine(targetImageFolder, newImageName);
                    string newRelativePath = "Images/" + newImageName;

                    // Copy ảnh sang thư mục chính
                    File.Copy(oldFullPath, newFullPath, true);

                    // Thay thế đường dẫn trong chuỗi HTML
                    htmlContent = htmlContent.Replace(oldSrc, newRelativePath);

                    extractedImages.Add(new ImageInfo { Path = newRelativePath });
                }
            }

            // Clean HTML sau khi đã sửa xong đường dẫn ảnh
            htmlContent = CleanHtml(htmlContent);

            return new CauHoiImport
            {
                Html = htmlContent,
                Images = extractedImages
            };
        }

        private static string CleanHtml(string htmlString)
        {
            if (string.IsNullOrEmpty(htmlString)) return "";

            // 1. Giải mã các ký tự thực thể (như &#7897; -> ộ) để tránh lỗi font Aptos
            htmlString = System.Net.WebUtility.HtmlDecode(htmlString);

            // 2. Loại bỏ các thẻ rác của Word Interop
            htmlString = Regex.Replace(htmlString, @"<(style|script|meta|link)[^>]*>.*?</\1>", "", RegexOptions.Singleline | RegexOptions.IgnoreCase);
            htmlString = Regex.Replace(htmlString, @"", "", RegexOptions.Singleline);

            // 3. Xử lý các ký tự đặc biệt gây lỗi font Aptos/Arial (Cách an toàn thay cho .Replace(""))
            // Regex này sẽ tìm các ký tự không thuộc bảng mã Latin/Tiếng Việt chuẩn và loại bỏ chúng
            htmlString = Regex.Replace(htmlString, @"[^\x00-\x7F\u00A0-\u024F\u1E00-\u1EFF\s\w\d\<\>\/\""\'\=\-\;\(\)\{\}\[\]\.\,]", "");

            // 4. Dọn dẹp khoảng trắng dư thừa
            htmlString = htmlString.Replace("&nbsp;", " ");
            htmlString = Regex.Replace(htmlString, @"\s+", " ");

            return htmlString.Trim();
        }


        public static CauHoiImport ConvertWordToHtmlAndExtractImages(string filePath, string imageFolder)
        {
            int imageCounter = 1;
            List<ImageInfo> extractedImages = new List<ImageInfo>(); // Lưu ý: ImageInfo này là class của bạn
            byte[] byteArray = File.ReadAllBytes(filePath);

            using (MemoryStream memStream = new MemoryStream())
            {
                memStream.Write(byteArray, 0, byteArray.Length);

                using (WordprocessingDocument doc = WordprocessingDocument.Open(memStream, true))
                {
                    HtmlConverterSettings settings = new HtmlConverterSettings()
                    {
                        FabricateCssClasses = true,
                        CssClassPrefix = "docx-",
                        PageTitle = "CauHoi",
                        ImageHandler = imageInfo =>
                        {
                            // 1. Lấy thông tin ảnh
                            string extension = imageInfo.ContentType.Split('/')[1];
                            string timeStamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");

                            string imageName = $"img_{timeStamp}_{Guid.NewGuid().ToString().Substring(0, 8)}.{extension}";

                            string fullPath = Path.Combine(imageFolder, imageName);
                            string relativePath = "Images/" + imageName;

                            // 2. Dùng cách cũ bạn đang chạy ổn để lưu
                            imageInfo.Bitmap.Save(fullPath, imageInfo.Bitmap.RawFormat);

                            // 3. Thêm vào danh sách để gán vào câu hỏi
                            extractedImages.Add(new ImageInfo // Đảm bảo dùng đúng class ImageInfo của bạn
                            {
                                Path = relativePath,
                                Order = imageCounter++
                            });

                            // 4. Trả về tag img
                            XElement img = new XElement(Xhtml.img,
                                new XAttribute(NoNamespace.src, relativePath),
                                imageInfo.ImgStyleAttribute,
                                imageInfo.AltText != null ? new XAttribute(NoNamespace.alt, imageInfo.AltText) : null
                            );

                            return img;
                        }
                    };

                    XElement html = HtmlConverter.ConvertToHtml(doc, settings);

                    // 🔥 CLEAN HTML TẠI ĐÂY
                    string htmlString = html.ToString(SaveOptions.DisableFormatting);

                    // 1. Xóa &nbsp;
                    htmlString = htmlString.Replace("&nbsp;", "");

                    // 2. Xóa ký tự non-breaking space (quan trọng)
                    htmlString = htmlString.Replace("\u00A0", "");

                    // 3. Xóa <p> rỗng
                    htmlString = Regex.Replace(htmlString, @"<p[^>]*>\s*</p>", "", RegexOptions.IgnoreCase);

                    // 4. Xóa khoảng trắng dư giữa các tag
                    htmlString = Regex.Replace(htmlString, @">\s+<", "><");

                    // 5. (OPTIONAL) fix p lồng nhau
                    htmlString = htmlString.Replace("<p><p", "<p").Replace("</p></p>", "</p>");

                    return new CauHoiImport
                    {
                        Html = htmlString,
                        Images = extractedImages
                    };
                }
            }
        }


        public static List<CauHoiImport> ParseQuestions(string html)
        {
            List<CauHoiImport> questions =
                new List<CauHoiImport>();

            var matches = Regex.Matches(
                html,
                @"\[CAUHOI\](.*?)\[/CAUHOI\]",
                RegexOptions.Singleline);

            for (int i = 0; i < matches.Count; i++)
            {

                string noiDungGoc = matches[i].Groups[1].Value;

                questions.Add(new CauHoiImport
                {
                    Html = noiDungGoc
                });
            }

            return questions;
        }


        public static void AttachImages(List<CauHoiImport> questions, List<ImageInfo> images)
        {
            int imgIndex = 0;

            foreach (var q in questions)
            {
                int imgCount = Regex.Matches(q.Html, "<img").Count;

                for (int i = 0; i < imgCount; i++)
                {
                    if (imgIndex >= images.Count)
                        break;

                    q.Images.Add(images[imgIndex]);
                    imgIndex++;
                }
            }
        }

        private void SaveFile(string NhomCauHoi, int IDMonHoc, string filePath)
        {
            try
            {
                List<CauHoiImport> questions;

                if (danhSachCauHoiChuanBiLuu.Count > 0)
                {
                    questions = new List<CauHoiImport>(danhSachCauHoiChuanBiLuu);
                }
                else
                {
                    string root = Utility.rootPath;
                    string imageFolder = Path.Combine(root, "Data", "Images");

                    Directory.CreateDirectory(imageFolder);

                    var result = ConvertWordToHtmlAndExtractImages(filePath, imageFolder);

                    questions = ParseQuestions(result.Html);
                    AttachImages(questions, result.Images);
                }

                foreach (var q in questions)
                {
                    cauHoiBLL.ThaoTacCauHoi_StoreV2(
                        q,
                        IDMonHoc,
                        NhomCauHoi,
                        filePath,
                        NguoiDung.UserName);
                }

                if (questions.Count > 0)
                {
                    MessageBox.Show("Import thành công: " + questions.Count + " câu hỏi");
                }
                else
                {
                    MessageBox.Show("Không có câu hỏi nào được chọn để lưu.");
                }
                danhSachCauHoiChuanBiLuu.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void LoadCauHoi(long idCauHoi)
        {
            try
            {
                LoadThongTinCauHoi(idCauHoi);

                // Lấy nội dung câu hỏi từ cơ sở dữ liệu
                byte[] noiDungBytes = cauHoiBLL.GetNoiDungCauHoi(idCauHoi);
                string fName = System.Windows.Forms.Application.StartupPath + @"\Trash\Cau" + "_" + DateTime.Now.ToString("yyyyMMddHHmmssfff") + ".rtf";

                File.WriteAllBytes(fName, noiDungBytes);

                string content = GetRTFContent(fName);

                // Hiển thị nội dung tài liệu RTF trên RichTextBox
                webBrowser1.DocumentText = content;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void LoadThongTinCauHoi(long idCauHoi)
        {
            try
            {
                // Gọi phương thức GetCauHoiById để lấy thông tin câu hỏi
                System.Data.DataTable dtCauHoi = cauHoiBLL.GetCauHoiById(idCauHoi);

                if (dtCauHoi != null && dtCauHoi.Rows.Count > 0)
                {
                    // Lấy giá trị IDMonHoc từ câu hỏi
                    int idMonHoc = Convert.ToInt32(dtCauHoi.Rows[0]["IDMonHoc"]);

                    // Gọi phương thức GetMonHocById để lấy thông tin môn học
                    System.Data.DataTable dtMonHoc = cauHoiBLL.GetMonHocById(idMonHoc);

                    if (dtMonHoc != null && dtMonHoc.Rows.Count > 0)
                    {
                        // Gọi phương thức GetKhoaById để lấy thông tin khoa
                        System.Data.DataTable dtKhoa = cauHoiBLL.GetKhoaByIdMon(idMonHoc);

                        if (dtKhoa != null && dtKhoa.Rows.Count > 0)
                        {
                            // Điền thông tin Khoa vào combobox cbbKhoa
                            cbbKhoa.Text = dtKhoa.Rows[0]["TenKhoa"].ToString();
                        }

                        // Điền thông tin Tên Môn vào combobox cbbTenMon
                        cbbTenMon.Text = dtMonHoc.Rows[0]["TenMon"].ToString();
                    }

                    // Điền thông tin Nhóm câu hỏi vào combobox cbbNhomCauHoi
                    cbbNhomCauHoi.Text = dtCauHoi.Rows[0]["NhomCauHoi"].ToString();
                    txtFilePath.Text = dtCauHoi.Rows[0]["FilePath"].ToString();
                    txtMaCauHoi.Text = dtCauHoi.Rows[0]["MaCauHoi"].ToString();
                    txtNguoiTao.Text = dtCauHoi.Rows[0]["HoTen"].ToString();
                    dtpTuNgay.Text = dtCauHoi.Rows[0]["NgayTao"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private string GetRTFContent(string rtfFilePath)
        {
            try
            {
                string content = "";

                if (File.Exists(rtfFilePath))
                {
                    Microsoft.Office.Interop.Word._Document doc;
                    Microsoft.Office.Interop.Word._Application app = new Microsoft.Office.Interop.Word.Application();

                    doc = app.Documents.Open(rtfFilePath, ReadOnly: true, Visible: false);

                    doc.ActiveWindow.Selection.WholeStory();
                    doc.ActiveWindow.Selection.Copy();

                    if (Clipboard.ContainsData(DataFormats.Rtf))
                    {
                        IDataObject dataObject = Clipboard.GetDataObject();
                        if (dataObject.GetDataPresent(DataFormats.Rtf))
                        {
                            content = dataObject.GetData(DataFormats.Rtf).ToString();
                        }
                    }
                    doc.Close();
                    app.Quit();
                }

                return content;
            }
            catch
            {
                return null;
            }
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            frm_TrangChu frmTrangChu = (frm_TrangChu)System.Windows.Forms.Application.OpenForms["FrmTrangChu"];

            FrmThongKeCauHoi frmThongKeCauHoi = new FrmThongKeCauHoi();
            AddFormcontrol(frmThongKeCauHoi);
        }
        public void AddFormcontrol(Form form)
        {
            if (System.Windows.Forms.Application.OpenForms.OfType<frm_TrangChu>().FirstOrDefault() is frm_TrangChu frm)
            {
                form.TopLevel = false;
                form.FormBorderStyle = FormBorderStyle.None;
                form.Dock = DockStyle.Fill;
                //frm_TrangChu frm_TrangChu = new frm_TrangChu();
                frm.panelDesktop.Controls.Clear();
                frm.panelDesktop.Controls.Add(form);
                frm.panelDesktop.Tag = form;
                form.BringToFront();
                form.Show();
            }
        }

        private void btnNhapMoi_Click(object sender, EventArgs e)
        {
            ResetComboboxSelected();
            ResetComboboxSelected();
        }

        private async void btnThem_Click(object sender, EventArgs e)
        {
            // Kiểm tra đã điền đủ thông tin chưa
            if (cbbKhoa.SelectedIndex == -1 || cbbTenMon.SelectedIndex == -1 || cbbNhomCauHoi.SelectedIndex == -1)
            {
                MessageBox.Show("Vui lòng nhập đầy đủ thông tin môn học.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Kiểm tra đã chọn file chưa
            if (string.IsNullOrWhiteSpace(txtFilePath.Text))
            {
                MessageBox.Show("Vui lòng chọn file trước khi kiểm tra.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int IdKhoa = Convert.ToInt32(cbbKhoa.SelectedValue);
            int IdMon = Convert.ToInt32(cbbTenMon.SelectedValue);
            int IdNhomCauHoi = Convert.ToInt32(cbbNhomCauHoi.SelectedValue);
            string filePath = txtFilePath.Text;

            // Bật hiệu ứng loading
            SetLoadingState(true);
            try
            {
                await RunAiCheckAndCollectQuestionsAsync(IdKhoa, IdMon, IdNhomCauHoi, filePath);

                SetButtonStatus("Add");
                txtMaCauHoi.Visible = false;
            }
            finally
            {
                // Tắt hiệu ứng loading
                SetLoadingState(false);
            }
        }

        // Chạy AI check và hỏi Yes/No cho từng câu hỏi trước khi đưa vào danh sách chờ lưu
        private async Task RunAiCheckAndCollectQuestionsAsync(int IdKhoa, int IdMon, int IdNhomCauHoi, string filePath)
        {
            try
            {
                // Kiểm tra xem DB có câu hỏi nào không
                System.Data.DataTable dtCheckExisting = cauHoiBLL.LoadCauHoiTheoMonHoc(IdMon);
                bool isDbEmpty = (dtCheckExisting == null || dtCheckExisting.Rows.Count == 0);

                List<CauHoiImport> questions = LoadQuestionsForReview(filePath);
                danhSachCauHoiChuanBiLuu.Clear();

                if (questions.Count == 0)
                {
                    MessageBox.Show("Không đọc được câu hỏi nào từ file Word.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // Nếu DB trống, thêm tất cả câu hỏi không cần AI check
                if (isDbEmpty)
                {
                    danhSachCauHoiChuanBiLuu.AddRange(questions);
                    MessageBox.Show($"Database không có câu hỏi nào. Đã thêm tất cả {questions.Count} câu hỏi vào danh sách chuẩn bị lưu (bỏ qua AI check).", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // Nếu DB có câu hỏi, chạy AI check bình thường
                string projectPath = @"D:\GEMINI_AI\GEMINI_AI\GEMINI_AI.csproj";
                var arguments = new List<string>
                {
                    "run",
                    "--project",
                    $"\"{projectPath}\"",
                    "--",
                    $"\"{IdKhoa}\"",
                    $"\"{IdMon}\"",
                    $"\"{IdNhomCauHoi}\"",
                    $"\"{filePath.TrimEnd('\\')}\"" // Xóa dấu gạch chéo ngược ở cuối nếu có
                };
                var psi = new ProcessStartInfo
                {
                    FileName = "dotnet",
                    Arguments = string.Join(" ", arguments),
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                using (var process = new Process())
                {
                    process.StartInfo = psi;
                    process.Start();

                    var outputTask = process.StandardOutput.ReadToEndAsync();
                    var errorTask = process.StandardError.ReadToEndAsync();

                    await WaitForExitAsyncCompat(process);

                    string output = await outputTask;
                    string error = await errorTask;

                    if (process.ExitCode != 0)
                    {
                        MessageBox.Show(BuildAiErrorMessage(error), "Lỗi AI", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    string filePathCompare = @"D:\Code chuong trinh\Compare\output.json";
                    List<RootObject> allResults = await GetRootObjectsFromFileAsync(filePathCompare);

                    for (int i = 0; i < questions.Count; i++)
                    {
                        RootObject inputQ = i < allResults.Count ? allResults[i] : null;
                        CauHoiImport question = questions[i];

                        string msg = BuildQuestionReviewMessage(question, inputQ, i + 1, questions.Count, allResults.Count);
                        DialogResult choice = MessageBox.Show(msg, $"Câu hỏi {i + 1}/{questions.Count}", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                        if (choice == DialogResult.Yes)
                        {
                            danhSachCauHoiChuanBiLuu.Add(question);
                        }
                    }

                    MessageBox.Show($"Đã chọn {danhSachCauHoiChuanBiLuu.Count}/{questions.Count} câu hỏi vào danh sách chuẩn bị lưu.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi khi kiểm tra trùng lặp: {ex.Message}", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private List<CauHoiImport> LoadQuestionsForReview(string filePath)
        {
            string root = Utility.rootPath;
            string imageFolder = Path.Combine(root, "Data", "Images");

            Directory.CreateDirectory(imageFolder);

            var result = ConvertWordToHtmlAndExtractImages(filePath, imageFolder);
            var questions = ParseQuestions(result.Html);
            AttachImages(questions, result.Images);
            return questions;
        }

        private static string HtmlToPlainText(string html)
        {
            if (string.IsNullOrEmpty(html)) return "";

            html = CleanHtml(html);

            // đổi <br>, </p> thành xuống dòng
            html = Regex.Replace(html, @"<br\s*/?>", "\n", RegexOptions.IgnoreCase);
            html = Regex.Replace(html, @"</p>", "\n", RegexOptions.IgnoreCase);

            // xóa toàn bộ tag html
            html = Regex.Replace(html, "<.*?>", "");

            html = System.Net.WebUtility.HtmlDecode(html);

            return html.Trim();
        }

        public string LoadQuestion(string htmlContent)
        {
            try
            {
                string physicalPath = Path.Combine(Utility.rootPath, "Data");

                // Convert src ảnh sang đường dẫn tuyệt đối
                //htmlContent = ConvertImageSrcToAbsolute(htmlContent, physicalPath);

                string fullHtml = $@"<!DOCTYPE html>
                <html>
                <head>
                    <meta charset='utf-8'>
                    <style>
                        body {{
                            font-family: 'Times New Roman';
                            font-size: 14pt;
                            padding: 20px;
                        }}

                        p {{
                            margin-bottom: 10px;
                        }}
                    </style>
                </head>
                <body>
                    {htmlContent}
                </body>
                </html>";
                return fullHtml;
            }
            catch (Exception ex)
            {
                return ex.Message;
            }
        }

        private string BuildQuestionReviewMessage(CauHoiImport question, RootObject inputQ, int questionIndex, int totalQuestions, int aiResultCount)
        {
            string message = $"Câu hỏi {questionIndex}/{totalQuestions}\n\n";
            message += $"Nội dung: {TrimForMessageBox(question.Html)}\n\n";

            if (inputQ == null || inputQ.Results == null || inputQ.Results.Count == 0)
            {
                message += "Không phát hiện câu trùng lặp cho câu này.\n";
            }
            else
            {
                // Lấy 5 câu có tỉ lệ trùng lặp cao nhất
                var topResults = inputQ.Results
                .OrderByDescending(x => x.TuongDongNguNghiaPhanTram)
                .Take(5)
                .ToList();

                message += $"Tổng số câu trùng lặp: {inputQ.Results.Count}\n";
                message += $"Hiển thị {topResults.Count} câu có tỉ lệ trùng lặp cao nhất:\n";

                int idx = 1;
                foreach (var dup in topResults)
                {
                    message += $"\n--- Trùng #{idx} ---\n";
                    message += $" Mã câu hỏi: {dup.MaCauHoi}\n";
                    message += $" Câu hỏi: {HtmlToPlainText(dup.NoiDungHtml)}\n";
                    message += $" Tỉ lệ trùng lặp: {dup.TuongDongNguNghiaPhanTram}%\n";
                    message += $" Mức độ: {dup.MucDoTuongDong}\n";
                    idx++;
                }

                // Nếu có nhiều hơn 5 câu, thông báo số câu còn lại
                if (inputQ.Results.Count > 5)
                {
                    message += $"\n... và {inputQ.Results.Count - 5} câu trùng lặp khác với tỉ lệ thấp hơn.\n";
                }
            }

            if (questionIndex > aiResultCount)
            {
                message += "\n Lưu ý: Không tìm thấy dữ liệu AI tương ứng cho câu này.\n";
            }

            message += "\n Chọn Yes để thêm câu này vào danh sách chuẩn bị lưu\n❌ Chọn No để bỏ qua.";
            return message;
        }
        private string TrimForMessageBox(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return string.Empty;

            string clean = Regex.Replace(text, "<.*?>", string.Empty);
            clean = clean.Replace("&nbsp;", " ").Replace("\r", " ").Replace("\n", " ");
            return clean.Length <= 250 ? clean : clean.Substring(0, 250) + "...";
        }

        private string BuildAiErrorMessage(string rawError)
        {
            if (string.IsNullOrWhiteSpace(rawError))
                return "Check thất bại. GEMINI_AI trả về lỗi không xác định.";

            if (rawError.IndexOf("Invalid column name 'IDNhomCauHoi'", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "Check thất bại: CSDL không có cột IDNhomCauHoi. " +
                       "Bạn cần sửa câu SQL trong project GEMINI_AI để dùng đúng cột hiện có " +
                       "(thường là MaNhom/NhomCauHoi hoặc join sang bảng nhóm câu hỏi).";
            }

            string firstLine = rawError
                .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .FirstOrDefault();

            return string.IsNullOrWhiteSpace(firstLine)
                ? "Check thất bại. Vui lòng xem log GEMINI_AI để biết chi tiết."
                : "Check thất bại: " + firstLine;
        }

        // Hàm đọc file output.json dạng array RootObject
        public async Task<List<RootObject>> GetRootObjectsFromFileAsync(string filePath)
        {
            try
            {
                if (!File.Exists(filePath))
                {
                    Console.WriteLine("File không tồn tại!");
                    return new List<RootObject>();
                }

                string jsonContent = await Task.Run(() => File.ReadAllText(filePath));
                var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                var rootList = JsonSerializer.Deserialize<List<RootObject>>(jsonContent, options);
                return rootList ?? new List<RootObject>();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Lỗi khi đọc file: {ex.Message}");
                return new List<RootObject>();
            }
        }


        private async Task<string> RunAiCheckAsync(int IdKhoa, int IdMon, int IdNhomCauHoi, string filePath)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException("Không tìm thấy file đề để check.", filePath);

            string projectPath = @"D:\GEMINI_AI\GEMINI_AI\GEMINI_AI.csproj";

            var psi = new ProcessStartInfo
            {
                FileName = "dotnet",
                Arguments = $"run --project \"{projectPath}\" -- \"{IdKhoa}\" \"{IdMon}\" \"{IdNhomCauHoi}\" \"{filePath}\"",
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true
            };

            using (var process = new Process())
            {
                process.StartInfo = psi;
                process.Start();

                var outputTask = process.StandardOutput.ReadToEndAsync();
                var errorTask = process.StandardError.ReadToEndAsync();

                await WaitForExitAsyncCompat(process);

                string output = await outputTask;
                string error = await errorTask;

                if (process.ExitCode != 0)
                    throw new Exception("Check thất bại:\n" + error);
                if (!string.IsNullOrWhiteSpace(output))
                {
                    string filePathCompare = @"D:\Code chuong trinh\Compare\output.json";
                    List<QuestionResult> results = await GetResultsFromFileAsync(filePathCompare);
                    if (results.Count > 0)
                    {
                        Console.WriteLine($"Đã lấy được {results.Count} câu hỏi.");
                    }
                }
                return string.IsNullOrWhiteSpace(output) ? "Check hoàn tất." : output;
            }
        }

        private static Task WaitForExitAsyncCompat(Process process)
        {
            var tcs = new TaskCompletionSource<bool>();
            process.EnableRaisingEvents = true;
            process.Exited += (s, e) => tcs.TrySetResult(true);

            if (process.HasExited)
                tcs.TrySetResult(true);

            return tcs.Task;
        }

        public async Task<List<QuestionResult>> GetResultsFromFileAsync(string filePath)
        {
            try
            {
                if (!File.Exists(filePath))
                {
                    Console.WriteLine("File không tồn tại!");
                    return new List<QuestionResult>();
                }

                // Giữ nguyên signature async Task
                string jsonContent = await Task.Run(() => File.ReadAllText(filePath));

                // Giải mã JSON thành RootObject
                var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                var root = JsonSerializer.Deserialize<RootObject>(jsonContent, options);

                return root?.Results ?? new List<QuestionResult>();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Lỗi khi đọc file: {ex.Message}");
                return new List<QuestionResult>();
            }
        }

        private void btnSua_Click(object sender, EventArgs e)
        {
            SetButtonStatus("Edit");
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (txtMaCauHoi.Text != null && txtMaCauHoi.Text != "")
            {
                DialogResult result = MessageBox.Show("Bạn có chắc muốn xóa câu hỏi " + txtMaCauHoi.Text + " không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                if (result == DialogResult.Yes)
                {
                    EnumDto.eThaoTac eThaoTac = EnumDto.eThaoTac.xoa;
                    idMonHoc = cauHoiBLL.ThaoTacCauHoi_Store(idCauHoi, txtMaCauHoi.Text, null, 0, null, null, null, eThaoTac);
                    MessageBox.Show("Xóa thành công");
                }
            }
            else
            {
                MessageBox.Show("Chưa có câu hỏi được chọn");
            }
        }

        private void btnHuy_Click(object sender, EventArgs e)
        {
            SetButtonStatus("Cancel");
            txtMaCauHoi.Visible = true;
        }
        private void SetButtonStatus(string action)
        {
            switch (action)
            {
                case "Add":
                    idCauHoi = 0;
                    btnThem.Enabled = false;
                    btnSua.Enabled = false;
                    btnXoa.Enabled = false;
                    btnTroVe.Enabled = false;
                    btnNhapMoi.Enabled = true;
                    btnLuu.Enabled = true;
                    btnHuy.Enabled = true;
                    break;
                case "Edit":
                    btnThem.Enabled = false;
                    btnSua.Enabled = false;
                    btnXoa.Enabled = false;
                    btnTroVe.Enabled = false;
                    btnNhapMoi.Enabled = true;
                    btnLuu.Enabled = true;
                    btnHuy.Enabled = true;
                    break;
                case "Cancel":
                    btnThem.Enabled = isBtnThemVisible;
                    btnSua.Enabled = isBtnSuaVisible;
                    btnXoa.Enabled = isBtnXoaVisible;
                    btnTroVe.Enabled = true;
                    btnNhapMoi.Enabled = true;
                    btnLuu.Enabled = false;
                    btnHuy.Enabled = false;
                    break;
                case "Save":
                    btnThem.Enabled = true;
                    btnSua.Enabled = true;
                    btnXoa.Enabled = true;
                    btnNhapMoi.Enabled = true;
                    btnTroVe.Enabled = true;
                    btnLuu.Enabled = false;
                    btnHuy.Enabled = false;
                    break;
            }
        }

        // Bật/Tắt trạng thái loading - vô hiệu hóa các nút và thay đổi con trỏ chuột
        private void SetLoadingState(bool isLoading)
        {
            if (isLoading)
            {
                // Hiển thị con trỏ chuột loading
                this.Cursor = Cursors.WaitCursor;

                // Vô hiệu hóa tất cả các nút
                btnThem.Enabled = false;
                btnSua.Enabled = false;
                btnXoa.Enabled = false;
                btnLuu.Enabled = false;
                btnHuy.Enabled = false;
                btnNhapMoi.Enabled = false;
                btnNhap.Enabled = false;
                btnTroVe.Enabled = false;

                // Vô hiệu hóa các control khác
                cbbKhoa.Enabled = false;
                cbbTenMon.Enabled = false;
                cbbNhomCauHoi.Enabled = false;
                dtpTuNgay.Enabled = false;
                txtFilePath.Enabled = false;
                txtMaCauHoi.Enabled = false;
            }
            else
            {
                // Khôi phục con trỏ chuột bình thường
                this.Cursor = Cursors.Default;

                // Bật lại các nút theo quyền người dùng
                btnThem.Enabled = isBtnThemVisible;
                btnSua.Enabled = isBtnSuaVisible;
                btnXoa.Enabled = isBtnXoaVisible;
                btnTroVe.Enabled = true;

                // Bật lại các control khác
                cbbKhoa.Enabled = true;
                cbbTenMon.Enabled = true;
                cbbNhomCauHoi.Enabled = true;
                dtpTuNgay.Enabled = true;
                txtFilePath.Enabled = true;
                txtMaCauHoi.Enabled = true;
                btnNhap.Enabled = true;
                btnNhapMoi.Enabled = true;
            }
        }

    }
}
