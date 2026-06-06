using System;
using System.Collections.Generic;
using System.Windows.Forms;
using BLL;
using DTO;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using OpenXmlPowerTools;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ImageInfo = DTO.ImageInfo;
using System.Net;
using DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml;
using System.Text;
using System.Linq;
using System.Security.Cryptography;
using HtmlAgilityPack;
using Microsoft.Office.Interop.Word;
using System.Runtime.InteropServices;
using Paragraph = DocumentFormat.OpenXml.Wordprocessing.Paragraph;
using Styles = DocumentFormat.OpenXml.Wordprocessing.Styles;
using Document = DocumentFormat.OpenXml.Wordprocessing.Document;
using Break = DocumentFormat.OpenXml.Wordprocessing.Break;
using Application = System.Windows.Forms.Application;

namespace NganHangCauHoiThi.UserControls
{
    public partial class UC_ViewCauHoi : UserControl
    {
        public event EventHandler OnThoatClicked;
        public event EventHandler<long> OnYeuCauSua;
        public long idCauHoi = 0;
        CauHoiBLL cauHoiBLL = new CauHoiBLL();
        NhomQuyenBLL nhomQuyenBLL = new NhomQuyenBLL();
        public UC_ViewCauHoi()
        {
            InitializeComponent();
            webBrowser1.ScriptErrorsSuppressed = true;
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
                    btnSua.Enabled = false;
                    btnXoa.Enabled = false;
                }
                else if (quyen != "4")
                {
                    if (!quyen.Contains("2"))
                    {
                        btnSua.Enabled = false;
                    }
                    if (!quyen.Contains("3"))
                    {
                        btnXoa.Enabled = false;
                    }
                }
            }
        }



        private void UC_CauHoi_Load(object sender, EventArgs e)
        {
            //Phan quyen nguoi dung 
            LoadQuyen(NguoiDung.MaNhomNguoiSuDung, this.Name);
            handleVisibleButton(false);
            if (idCauHoi > 0)
            {
                LoadCauHoi(idCauHoi);
            }
        }


        public void LoadCauHoi(long idCauHoi)
        {
            try
            {
                LoadThongTinCauHoi(idCauHoi);

                // Lấy nội dung câu hỏi từ cơ sở dữ liệu
                string noiDungCauHoiHTML = cauHoiBLL.GetNoiDungCauHoiHtml(idCauHoi);

                LoadQuestion(noiDungCauHoiHTML);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        public void LoadQuestion222(string htmlContent)
        {
            try
            {
                string physicalPath = Path.Combine(Utility.rootPath, "Data") + "\\";
                string baseUri = new Uri(physicalPath).AbsoluteUri;

                string fullHtml = $@"<!DOCTYPE html>
                <html>
                <head>
                    <meta charset='utf-8'>
                    <meta http-equiv='X-UA-Compatible' content='IE=edge'>
                    <base href='{baseUri}'>
                    <style>
                        body {{ 
                            font-family: 'Times New Roman'; 
                            font-size: 14pt; 
                            padding: 20px; 
                        }}
                        .content-wrapper {{
                            display: flex;
                            flex-wrap: wrap;   
                            justify-content: center; 
                            align-items: center;
                            gap: 15px;        
                        }}

                        img {{ 
                            max-width: 150px;      
                            max-height: 150px;     
                            width: auto;           
                            height: auto;
                            display: block;        
                            margin: 0;             
                        }}

                        p {{ 
                            margin-bottom: 10px; 
                            width: 100%; 
                        }}
                    </style>
                </head>
                <body>
                    {htmlContent}
                </body>
                </html>";

                // Thay vì dùng Navigate + While, hãy dùng cách nạp trực tiếp an toàn hơn
                webBrowser1.DocumentText = "0"; // Reset nhẹ
                webBrowser1.Document.OpenNew(true);
                webBrowser1.Document.Write(fullHtml);

                webBrowser1.Refresh();
            }
            catch (Exception ex)
            {
                // Tránh app văng khi có lỗi xử lý chuỗi
                Console.WriteLine(ex.Message);
            }
        }

        public void LoadQuestion(string htmlContent)
        {
            try
            {
                string physicalPath = Path.Combine(Utility.rootPath, "Data");

                // 🔥 Convert toàn bộ src ảnh sang full path
                htmlContent = ConvertImageSrcToAbsolute(htmlContent, physicalPath);

                string fullHtml = $@"<!DOCTYPE html>
                <html>
                <head>
                    <meta charset='utf-8'>
                    <meta http-equiv='X-UA-Compatible' content='IE=edge'>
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

                webBrowser1.DocumentText = fullHtml;
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
            }
        }
        private string ConvertImageSrcToAbsolute(string html, string rootPath)
        {
            return System.Text.RegularExpressions.Regex.Replace(
                html,
                "<img[^>]+src=[\"']([^\"']+)[\"']",
                match =>
                {
                    string originalTag = match.Value;
                    string src = match.Groups[1].Value;

                    // Nếu đã là absolute thì bỏ qua
                    if (src.StartsWith("http") || src.StartsWith("file:///"))
                        return originalTag;

                    try
                    {
                        // Chuẩn hóa path
                        string fullPath = Path.Combine(rootPath, src.Replace("/", "\\"));

                        // Debug (rất quan trọng)
                        if (!File.Exists(fullPath))
                        {
                            Console.WriteLine("❌ Không tìm thấy: " + fullPath);
                            return originalTag;
                        }

                        // Convert sang URI chuẩn
                        string fileUri = new Uri(fullPath).AbsoluteUri;

                        // Replace đúng src
                        return originalTag.Replace(src, fileUri);
                    }
                    catch
                    {
                        return originalTag;
                    }
                },
                System.Text.RegularExpressions.RegexOptions.IgnoreCase
            );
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
                            txtKhoa.Text = dtKhoa.Rows[0]["TenKhoa"].ToString();
                        }

                        // Điền thông tin Tên Môn vào combobox cbbTenMon
                        txtMon.Text = dtMonHoc.Rows[0]["TenMon"].ToString();
                    }

                    // Điền thông tin Nhóm câu hỏi vào combobox cbbNhomCauHoi
                    txtNhomCauHoi.Text = dtCauHoi.Rows[0]["NhomCauHoi"].ToString();
                    txtMaCauHoi.Text = dtCauHoi.Rows[0]["MaCauHoi"].ToString();
                    txtNguoiTao.Text = dtCauHoi.Rows[0]["HoTen"].ToString();
                    txtNgayTao.Text = dtCauHoi.Rows[0]["NgayTao"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            // Khi bấm nút thoát, kích hoạt sự kiện
            OnThoatClicked?.Invoke(this, EventArgs.Empty);
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (idCauHoi > 0)
            {
                DialogResult result = MessageBox.Show("Bạn có chắc muốn xóa câu hỏi " + txtMaCauHoi.Text + " không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                if (result == DialogResult.Yes)
                {
                    EnumDto.eThaoTac eThaoTac = EnumDto.eThaoTac.xoa;
                    long resultExc = cauHoiBLL.ThaoTacCauHoi_Store(idCauHoi, txtMaCauHoi.Text, null, 0, null, null, null, eThaoTac);
                    if (resultExc > 0)
                    {
                        MessageBox.Show("Xóa thành công");
                        OnThoatClicked?.Invoke(this, EventArgs.Empty);
                    }
                }
            }
            else
            {
                MessageBox.Show("Chưa có câu hỏi được chọn");
            }
        }

        private void btnSua_Click(object sender, EventArgs e)
        {
            this.handleFormSua();
        }

        private void handleFormSua(bool editMode = false)
        {

            handleVisibleButton(true);

            webBrowser1.Document.DomDocument.GetType().GetProperty("designMode").SetValue(webBrowser1.Document.DomDocument, "On", null);

        }

        private void handleVisibleButton(bool visible)
        {
            txtFilePath.Text = string.Empty;

            if (visible == true)
            {
                btnThoat.Visible = false;
                btnSua.Visible = false;
                btnXoa.Visible = false;

                btnHuySua.Visible = true;
                btnLuuSua.Visible = true;
                PanelFilePath.Visible = true;
            }
            else
            {
                btnThoat.Visible = true;
                btnSua.Visible = true;
                btnXoa.Visible = true;

                btnHuySua.Visible = false;
                btnLuuSua.Visible = false;
                PanelFilePath.Visible = false;
            }
        }

        private void btnHuySua_Click(object sender, EventArgs e)
        {
            this.handleVisibleButton(false);
            webBrowser1.Document.DomDocument.GetType().GetProperty("designMode").SetValue(webBrowser1.Document.DomDocument, "Off", null);
        }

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

        private void btnLuuSua_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(txtMaCauHoi.Text))
                {
                    MessageBox.Show("Không tìm thấy mã câu hỏi để cập nhật!", "Lỗi");
                    return;
                }

                string root = Utility.rootPath;
                string imageFolder = Path.Combine(root, "Data", "Images");
                string tempHtmlPath = Path.Combine(Application.StartupPath, "PreviewHtml", "temp_preview.html");

                CauHoiImport cauHoiCapNhat = new CauHoiImport();

                // TH1: Sửa bằng cách chọn file Word mới (txtFilePath chứa đường dẫn file vừa chọn)
                if (!string.IsNullOrEmpty(txtFilePath.Text) && File.Exists(txtFilePath.Text))
                {
                    // Kiểm tra file html tạm đã được tạo từ PreviewWordWithInterop chưa
                    if (!File.Exists(tempHtmlPath))
                    {
                        // Nếu chưa có file tạm, phải chạy Interop để tạo ra nó
                        PreviewWordWithInterop(txtFilePath.Text);
                    }

                    // 1. Sử dụng hàm xử lý HTML từ file tạm (giữ nguyên font/công thức)
                    var result = ProcessHtmlAndMoveImages(tempHtmlPath, imageFolder);

                    // 2. Parse câu hỏi
                    var questions = ParseQuestions(result.Html);

                    if (questions.Count == 0)
                    {
                        MessageBox.Show("Không tìm thấy tag [CAUHOI] trong file!", "Lỗi");
                        return;
                    }
                    if (questions.Count > 1)
                    {
                        MessageBox.Show($"File có {questions.Count} câu hỏi. Chế độ 'Sửa' chỉ cho phép nạp 1 câu!", "Cảnh báo");
                        return;
                    }

                    cauHoiCapNhat = questions[0];
                }
                else
                {
                    // TH2: Sửa trực tiếp trên WebBrowser (Người dùng gõ phím sửa trực tiếp)
                    string currentHtml = webBrowser1.Document?.Body?.InnerHtml;

                    // Xử lý dọn dẹp và lấy ảnh nếu người dùng dán ảnh mới vào
                    var result = ProcessAndSaveImagesFromHtml(currentHtml, imageFolder);
                    cauHoiCapNhat.Html = CleanHtml(result.Html); // Hàm CleanHtml đã sửa lỗi font ở bước trước
                    cauHoiCapNhat.Images = result.Images;
                }

                // 3. Thực hiện Update vào Database 
                cauHoiBLL.CapNhatCauHoi_Store(idCauHoi, cauHoiCapNhat, txtFilePath.Text, NguoiDung.UserName);

                // 4. Dọn dẹp sau khi lưu thành công
                if (File.Exists(tempHtmlPath))
                {
                    webBrowser1.Navigate("about:blank");
                    // Xóa file tạm để lần sau không bị lẫn dữ liệu cũ
                    string previewDir = Path.GetDirectoryName(tempHtmlPath);
                    try { Directory.Delete(previewDir, true); } catch { }
                }

                MessageBox.Show("Cập nhật thành công!");
                handleVisibleButton(false);
                LoadCauHoi(idCauHoi); // Load lại để hiển thị nội dung mới nhất
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi cập nhật: " + ex.Message);
            }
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



        private bool IsValidQuestionFormat(string html)
        {
            if (string.IsNullOrEmpty(html)) return false;

            // 1. Lấy text thuần để loại bỏ các thẻ span/div chen vào giữa chữ [CAUHOI]
            string plainText = Regex.Replace(html, "<.*?>", string.Empty);
            plainText = System.Net.WebUtility.HtmlDecode(plainText);

            // 2. Đếm số lượng thẻ mở [CAUHOI] và thẻ đóng [/CAUHOI] đúng chuẩn
            int openTags = Regex.Matches(plainText, @"\[CAUHOI\]").Count;
            int closeTags = Regex.Matches(plainText, @"\[/CAUHOI\]").Count;

            // 3. Tìm các thẻ sai chính tả phổ biến (ví dụ [CAU_HOI]) để cảnh báo
            bool hasWrongTag = Regex.IsMatch(plainText, @"\[CAU_HOI\]");

            if (hasWrongTag)
            {
                // Nếu có [CAU_HOI], ta coi như định dạng sai để bắt người dùng sửa
                return false;
            }

            // Trả về true nếu có ít nhất 1 câu và số thẻ mở = số thẻ đóng
            return openTags > 0 && openTags == closeTags;
        }

        public CauHoiImport ProcessAndSaveImagesFromHtml(string fullHtml, string imageFolder)
        {
            int imageCounter = 1;
            List<ImageInfo> extractedImages = new List<ImageInfo>();

            var doc = new HtmlAgilityPack.HtmlDocument();
            doc.LoadHtml(fullHtml);

            // 1. Xóa rác
            var nodesToDelete = doc.DocumentNode.SelectNodes("//style | //meta | //base | //script | //link");
            if (nodesToDelete != null)
            {
                foreach (var node in nodesToDelete) node.Remove();
            }

            if (!Directory.Exists(imageFolder)) Directory.CreateDirectory(imageFolder);

            // 2. Xử lý ảnh
            var imgNodes = doc.DocumentNode.SelectNodes("//img");
            if (imgNodes != null)
            {
                foreach (var img in imgNodes)
                {
                    string src = img.GetAttributeValue("src", "");
                    if (string.IsNullOrEmpty(src)) continue;

                    try
                    {
                        byte[] imageBytes = null;

                        // Lấy mảng byte từ các nguồn khác nhau
                        if (src.StartsWith("data:image"))
                        {
                            var match = Regex.Match(src, @"data:image/(?<type>.+?);base64,(?<data>.+)");
                            if (match.Success)
                            {
                                imageBytes = Convert.FromBase64String(match.Groups["data"].Value);
                            }
                        }
                        else if (src.StartsWith("http"))
                        {
                            using (WebClient client = new WebClient())
                            {
                                imageBytes = client.DownloadData(src);
                            }
                        }
                        else if (File.Exists(src))
                        {
                            imageBytes = File.ReadAllBytes(src);
                        }

                        if (imageBytes != null)
                        {
                            // LUÔN DÙNG .jpg ĐỂ ĐẢM BẢO IE HIỂN THỊ ĐƯỢC
                            string timeStamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                            string uniqueId = Guid.NewGuid().ToString().Substring(0, 8);
                            string imageName = $"img_{timeStamp}_{uniqueId}.jpg";

                            string fullPath = Path.Combine(imageFolder, imageName);
                            string relativePath = "Images/" + imageName;

                            // DÙNG MEMORYSTREAM ĐỂ ÉP ĐỊNH DẠNG VỀ JPEG
                            using (MemoryStream ms = new MemoryStream(imageBytes))
                            {
                                using (System.Drawing.Image originalImage = System.Drawing.Image.FromStream(ms))
                                {
                                    // Lưu dưới dạng Jpeg (chất lượng 90-100%)
                                    originalImage.Save(fullPath, System.Drawing.Imaging.ImageFormat.Jpeg);
                                }
                            }

                            // Cập nhật HTML
                            img.SetAttributeValue("src", relativePath);
                            img.Attributes.Remove("alt");
                            img.SetAttributeValue("width", "150");
                            img.SetAttributeValue("height", "150");
                            img.SetAttributeValue("style", "width:150px;height:150px;max-width:150px;");

                            extractedImages.Add(new ImageInfo { Path = relativePath, Order = imageCounter++ });
                        }

                        // Đưa ảnh vào thẻ P riêng để không bị lỗi lồng thẻ
                        var pWrapper = doc.CreateElement("p");
                        pWrapper.Attributes.Add("style", "text-align:center; margin:10px 0;");

                        var parent = img.ParentNode;
                        if (parent != null)
                        {
                            parent.ReplaceChild(pWrapper, img);
                            pWrapper.AppendChild(img);
                        }
                    }
                    catch (Exception ex)
                    {
                        // Ghi log nếu cần: Debug.WriteLine(ex.Message);
                    }
                }
            }

            // 3. Xóa sạch các thẻ span và dọn dẹp HTML
            string finalHtml = doc.DocumentNode.InnerHtml;
            // Loại bỏ tất cả các thẻ span vì chúng thường gây lỗi hiển thị trong IE/WebBrowser
            finalHtml = Regex.Replace(finalHtml, @"<span[^>]*>|</span>", "");

            return new CauHoiImport
            {
                Html = finalHtml.Trim(),
                Images = extractedImages
            };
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
                    if (doc.MainDocumentPart == null) return null;
                    if (doc.MainDocumentPart.StyleDefinitionsPart == null)
                    {
                        StyleDefinitionsPart part = doc.MainDocumentPart.AddNewPart<StyleDefinitionsPart>();
                        part.Styles = new Styles();
                        part.Styles.Save();
                    }
                    HtmlConverterSettings settings = new HtmlConverterSettings()
                    {
                        FabricateCssClasses = true,
                        CssClassPrefix = "docx-",
                        PageTitle = "CauHoi",
                        ImageHandler = imageInfo =>
                        {
                            // 1. Lấy thông tin ảnh
                            string timeStamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                            string uniqueId = Guid.NewGuid().ToString().Substring(0, 8);
                            string imageName = $"img_{timeStamp}_{uniqueId}.jpg";

                            string extension = imageInfo.ContentType.Split('/')[1];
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

                    return new CauHoiImport
                    {
                        Html = html.ToString(),
                        Images = extractedImages
                    };
                }
            }
        }

        public CauHoiImport ImportFromAltChunkWord(string filePath)
        {
            using (WordprocessingDocument doc = WordprocessingDocument.Open(filePath, false))
            {
                // 1. Tìm cái "mảnh ghép" HTML (AlternativeFormatImportPart)
                var altChunkPart = doc.MainDocumentPart.AlternativeFormatImportParts.FirstOrDefault();

                if (altChunkPart != null)
                {
                    using (Stream stream = altChunkPart.GetStream())
                    using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        // Đây chính là nội dung HTML gốc có chứa [CAUHOI]...[/CAUHOI]
                        string rawHtml = reader.ReadToEnd();

                        return new CauHoiImport
                        {
                            Html = rawHtml,
                            Images = new List<ImageInfo>() // Ảnh thường đã được nhúng sẵn (Base64) trong HTML này
                        };
                    }
                }
            }
            return null;
        }

        public CauHoiImport SmartImport(string filePath, string imageFolder)
        {
            using (WordprocessingDocument doc = WordprocessingDocument.Open(filePath, false))
            {
                // Kiểm tra xem file này có chứa mảnh ghép HTML (AltChunk) không
                bool hasAltChunk = doc.MainDocumentPart.AlternativeFormatImportParts.Any();

                if (hasAltChunk)
                {
                    // Nếu có AltChunk, gọi hàm đọc trực tiếp (nhanh, không lỗi part null)
                    return ImportFromAltChunkWord(filePath);
                }
                else
                {
                    // Nếu là file Word chuẩn (do người dùng tự soạn), dùng bộ convert ảnh
                    return ConvertWordToHtmlAndExtractImages(filePath, imageFolder);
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
                //string marker = "<p><b>Câu {STT} ({DIEM} điểm):</b></p>";

                string noiDungGoc = matches[i].Groups[1].Value;

                questions.Add(new CauHoiImport
                {
                    // Lưu nội dung đã có "vết" đánh dấu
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

        private void btnExportWord_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Word Document|*.docx";
            sfd.FileName = "CauHoi_Template.docx";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                // Lấy HTML từ DB hoặc từ WebBrowser
                string html = webBrowser1.Document.Body.InnerHtml;
                ExportHtmlToWord_OpenXml(html, sfd.FileName);

                MessageBox.Show("Xuất file Word thành công!");

                // Mở file ngay sau khi xuất
                //System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private string PrepareHtmlForWord(string htmlContent)
        {
            var doc = new HtmlAgilityPack.HtmlDocument();
            doc.LoadHtml(htmlContent);

            string rootDataPath = Path.Combine(Utility.rootPath, "Data"); // Đường dẫn gốc đến thư mục Data

            var imgNodes = doc.DocumentNode.SelectNodes("//img");
            if (imgNodes != null)
            {
                foreach (var img in imgNodes)
                {
                    string src = img.GetAttributeValue("src", "");

                    // Nếu src đang là đường dẫn tương đối (Images/...)
                    if (src.StartsWith("Images/"))
                    {
                        // Chuyển thành đường dẫn tuyệt đối mà Windows hiểu được
                        string absolutePath = Path.Combine(rootDataPath, src).Replace("/", "\\");
                        img.SetAttributeValue("src", absolutePath);
                    }
                    img.SetAttributeValue("width", "150");
                    img.SetAttributeValue("height", "150");
                    img.SetAttributeValue("style",
                "width:150px;height:150px;max-width:150px;max-height:150px;object-fit:contain;display:block;margin:10px auto;");
                }
            }

            return doc.DocumentNode.OuterHtml;
        }


        public void ExportHtmlToWord(string htmlContent, string savePath)
        {
            string finalHtmlContent = PrepareHtmlForWord(htmlContent);
            string fullHtml = $@"
            <html>
            <head>
                <meta charset='utf-8'>
                <style>
                    body {{ 
                        font-family: 'Times New Roman'; 
                        font-size: 14pt; 
                        padding: 20px; 
                    }}

                    /* Container bọc nội dung */
                    .content-container {{
                        display: flex;
                        flex-wrap: wrap;
                        justify-content: center;
                        align-items: center;
                        gap: 15px;
                    }} 
                     
                    img {{ 
                        width: 150px !important; 
                        height: 150px !important;   
                        display: block;
                        margin: 10px auto; 
                    }}

                    p {{ 
                        margin-bottom: 10px; 
                        width: 100%;
                    }}
                </style>
            </head>
            <body>
                <div class='content-container'>
                    <p>[CAUHOI]</p>
                    {finalHtmlContent}
                    <p>[/CAUHOI]</p>
                </div>
            </body>
            </html>";
            using (WordprocessingDocument wordDocument = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
                mainPart.Document = new Document(new Body());

                // --- KHẮC PHỤC LỖI NULL PART TẠI ĐÂY ---

                // 1. Thêm StylesPart (Bắt buộc)
                StyleDefinitionsPart stylePart = mainPart.AddNewPart<StyleDefinitionsPart>();
                stylePart.Styles = new Styles();
                stylePart.Styles.Save();

                // 2. Thêm DocumentSettingsPart (Bắt buộc với một số bản PowerTools)
                DocumentSettingsPart settingsPart = mainPart.AddNewPart<DocumentSettingsPart>();
                settingsPart.Settings = new Settings();
                settingsPart.Settings.Save();

                // 3. Thêm WebSettingsPart (Cực kỳ quan trọng khi làm việc với HTML)
                WebSettingsPart webPart = mainPart.AddNewPart<WebSettingsPart>();
                webPart.WebSettings = new WebSettings();
                webPart.WebSettings.Save();

                // --- KẾT THÚC PHẦN FIX ---

                string altChunkId = "AltChunkId1";
                AlternativeFormatImportPart chunk = mainPart.AddAlternativeFormatImportPart(AlternativeFormatImportPartType.Html, altChunkId);

                using (Stream chunkStream = chunk.GetStream())
                using (StreamWriter stringWriter = new StreamWriter(chunkStream, Encoding.UTF8))
                {
                    stringWriter.Write(fullHtml);
                }

                AltChunk altChunk = new AltChunk { Id = altChunkId };
                mainPart.Document.Body.Append(altChunk);

                mainPart.Document.Save();
            }
        }

        public void ExportHtmlToWord_OpenXml(string html, string filePath)
        {
            using (WordprocessingDocument wordDoc =
                WordprocessingDocument.Create(filePath, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = wordDoc.AddMainDocumentPart();
                mainPart.Document = new Document(new Body());

                Body body = mainPart.Document.Body;
                body.Append(CreateTextParagraph("[CAUHOI]"));
                HtmlAgilityPack.HtmlDocument htmlDoc = new HtmlAgilityPack.HtmlDocument();
                htmlDoc.LoadHtml(html);

                foreach (var node in htmlDoc.DocumentNode.ChildNodes)
                {
                    ProcessNode(node, body, mainPart);
                }
                body.Append(CreateTextParagraph("[/CAUHOI]"));
                mainPart.Document.Save();
            }
        }

        private Paragraph CreateTextParagraph(string text)
        {
            return new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines()
                    {
                        Before = "0",
                        After = "0",
                        Line = "240", // dòng đơn
                        LineRule = LineSpacingRuleValues.Auto
                    }
                ),
                new Run(
                    new Text(text)
                    {
                        Space = SpaceProcessingModeValues.Preserve
                    }
                )
            );
        }

        private void ProcessNode(HtmlAgilityPack.HtmlNode node, Body body, MainDocumentPart mainPart)
        {
            if (node.Name == "p")
            {
                if (string.IsNullOrWhiteSpace(node.InnerText) && node.SelectSingleNode(".//img") == null)
                    return;
                Paragraph para = new Paragraph();

                foreach (var child in node.ChildNodes)
                {
                    ProcessInlineNode(child, para, mainPart);
                }

                body.Append(para);
            }
        }

        private void ProcessInlineNode(HtmlAgilityPack.HtmlNode node, Paragraph para, MainDocumentPart mainPart)
        {
            // TEXT
            if (node.NodeType == HtmlNodeType.Text)
            {
                string text = node.InnerText;
                if (string.IsNullOrWhiteSpace(text) || text.Replace("&nbsp;", "").Trim() == "")
                    return;
                Run run = new Run(
                        new Text(text)
                        {
                            Space = SpaceProcessingModeValues.Preserve
                        });

                para.Append(run);
            }

            // SPAN / DIV → duyệt tiếp
            else if (node.Name == "span" || node.Name == "div")
            {
                foreach (var child in node.ChildNodes)
                {
                    ProcessInlineNode(child, para, mainPart);
                }
            }

            // BOLD
            else if (node.Name == "b" || node.Name == "strong")
            {
                Run run = new Run();
                run.RunProperties = new RunProperties(new Bold());

                run.Append(new Text(node.InnerText)
                {
                    Space = SpaceProcessingModeValues.Preserve
                });

                para.Append(run);
            }

            // ITALIC
            else if (node.Name == "i" || node.Name == "em")
            {
                Run run = new Run();
                run.RunProperties = new RunProperties(new Italic());

                run.Append(new Text(node.InnerText)
                {
                    Space = SpaceProcessingModeValues.Preserve
                });

                para.Append(run);
            }

            // UNDERLINE
            else if (node.Name == "u")
            {
                Run run = new Run();
                run.RunProperties = new RunProperties(
                    new Underline() { Val = UnderlineValues.Single });

                run.Append(new Text(node.InnerText)
                {
                    Space = SpaceProcessingModeValues.Preserve
                });

                para.Append(run);
            }

            // LINE BREAK
            else if (node.Name == "br")
            {
                para.Append(new Run(new Break()));
            }

            // IMAGE
            else if (node.Name == "img")
            {
                AddImageToParagraph(node, para, mainPart);
            }
        }

        private void AddImageToParagraph(HtmlAgilityPack.HtmlNode imgNode, Paragraph para, MainDocumentPart mainPart)
        {
            string src = imgNode.GetAttributeValue("src", "");

            if (src.StartsWith("Images/"))
            {
                string root = Path.Combine(Utility.rootPath, "Data");
                src = Path.Combine(root, src);
            }

            if (!File.Exists(src)) return;

            byte[] imageBytes = File.ReadAllBytes(src);

            ImagePart imagePart = mainPart.AddImagePart(ImagePartType.Jpeg);

            using (var stream = new MemoryStream(imageBytes))
            {
                imagePart.FeedData(stream);
            }

            // 🔥 lấy width/height từ style HTML
            string style = imgNode.GetAttributeValue("style", "");

            long widthEmu = 990000L;
            long heightEmu = 990000L;

            double maxWidthInch = 2.5; // 👈 giới hạn tối đa (tùy bạn: 2 → 3 inch đẹp)

            if (style.Contains("width"))
            {
                var match = System.Text.RegularExpressions.Regex.Match(style, @"width:\s*([\d\.]+)in");
                if (match.Success)
                {
                    double inch = double.Parse(match.Groups[1].Value);

                    // 🔥 FIX: giới hạn kích thước
                    inch = Math.Min(inch, maxWidthInch);

                    widthEmu = (long)(inch * 914400);
                }
            }

            if (style.Contains("height"))
            {
                var match = System.Text.RegularExpressions.Regex.Match(style, @"height:\s*([\d\.]+)in");
                if (match.Success)
                {
                    double inch = double.Parse(match.Groups[1].Value);

                    // scale theo width (giữ tỉ lệ)
                    double scale = inch / double.Parse(
                        System.Text.RegularExpressions.Regex.Match(style, @"width:\s*([\d\.]+)in").Groups[1].Value
                    );

                    heightEmu = (long)(widthEmu * scale);
                }
            }

            AddImageToBody(mainPart.GetIdOfPart(imagePart), para, widthEmu, heightEmu);
        }
        private void AddImageToBody(string relationshipId, Paragraph para, long width, long height)
        {
            var element =
                new Drawing(
                    new DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline(
                        new DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent()
                        {
                            Cx = width,
                            Cy = height
                        },
                        new DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent()
                        {
                            LeftEdge = 0L,
                            TopEdge = 0L,
                            RightEdge = 0L,
                            BottomEdge = 0L
                        },
                        new DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties()
                        {
                            Id = (UInt32Value)1U,
                            Name = "Picture"
                        },
                        new DocumentFormat.OpenXml.Drawing.Wordprocessing.NonVisualGraphicFrameDrawingProperties(
                            new DocumentFormat.OpenXml.Drawing.GraphicFrameLocks() { NoChangeAspect = true }
                        ),
                        new DocumentFormat.OpenXml.Drawing.Graphic(
                            new DocumentFormat.OpenXml.Drawing.GraphicData(
                                new DocumentFormat.OpenXml.Drawing.Pictures.Picture(
                                    new DocumentFormat.OpenXml.Drawing.Pictures.NonVisualPictureProperties(
                                        new DocumentFormat.OpenXml.Drawing.Pictures.NonVisualDrawingProperties()
                                        {
                                            Id = (UInt32Value)0U,
                                            Name = "Image.jpg"
                                        },
                                        new DocumentFormat.OpenXml.Drawing.Pictures.NonVisualPictureDrawingProperties()
                                    ),
                                    new DocumentFormat.OpenXml.Drawing.Pictures.BlipFill(
                                        new DocumentFormat.OpenXml.Drawing.Blip()
                                        {
                                            Embed = relationshipId,
                                            CompressionState =
                                            DocumentFormat.OpenXml.Drawing.BlipCompressionValues.Print
                                        },
                                        new DocumentFormat.OpenXml.Drawing.Stretch(
                                            new DocumentFormat.OpenXml.Drawing.FillRectangle()
                                        )
                                    ),
                                    new DocumentFormat.OpenXml.Drawing.Pictures.ShapeProperties(
                                        new DocumentFormat.OpenXml.Drawing.Transform2D(
                                            new DocumentFormat.OpenXml.Drawing.Offset() { X = 0L, Y = 0L },
                                            new DocumentFormat.OpenXml.Drawing.Extents()
                                            {
                                                Cx = width,
                                                Cy = height
                                            }
                                        ),
                                        new DocumentFormat.OpenXml.Drawing.PresetGeometry(
                                            new DocumentFormat.OpenXml.Drawing.AdjustValueList()
                                        )
                                        { Preset = DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Rectangle }
                                    )
                                )
                            )
                            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }
                        )
                    )
                );

            para.Append(new Run(element));
        }
    }
}
