using BLL;
using DTO;
using Guna.UI.WinForms;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using DevComponents.DotNetBar.Controls;
using System.Diagnostics;
using OpenXmlPowerTools;
using DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Wordprocessing;
using Color = System.Drawing.Color;
using Document = DocumentFormat.OpenXml.Wordprocessing.Document;
using System.Xml.Linq;
using HtmlAgilityPack;
using System.Text.RegularExpressions;

namespace NganHangCauHoiThi.UserControls
{
    public partial class UcLoadTaoDeThi : UserControl
    {
        #region Var
        CauHoiBLL cHoiBll = new CauHoiBLL();
        CauTrucDeThiBus cauTrucDeBus = new CauTrucDeThiBus();

        static string connec = $@"Data Source={ServerShareDto.serverName};Initial Catalog = {ServerShareDto.dataBase}; Integrated Security = True";
        SqlConnection connection = new SqlConnection(connec);
        SqlDataAdapter adap;
        SqlCommand cmd;

        string urlRtf = "";
        List<string> lstUrlRtf = new List<string>();
        List<string> lstNhomCau = new List<string>();
        List<string> lstNhomCauDaChon = new List<string>();
        List<string> lstNhomCauSelect = new List<string>();
        HashSet<int> lstIDCauHoi = new HashSet<int>();
        List<int> lstIDCauHoiUsed = new List<int>();
        List<int> lstDiemDaChon = new List<int>();

        public CauTrucDeThiDTO cauTrucDeDto = new CauTrucDeThiDTO();
        public int idKhoa = 0, idMonHoc = 0, soLuongCau = 0, kieuLoad = 0, tongDiemChon = 0;
        public string nhomCau = "", arrIDCauHoi = "", maKhoa = "", maMon = "", maPA = "";


        System.Data.DataTable dtListCauHoi = new System.Data.DataTable();
        private System.Data.DataTable dtCauTrucDe;
        private Boolean isTaoDe = false;
        private long idCauTruDeThi = 0;
        private string tempDocxPath = string.Empty;
        private string tempRtfPath = string.Empty;

        private void btnExport_Click(object sender, EventArgs e)
        {
            ExportFile();
        }

        private string local = "";

        #endregion
        private void btnTaoDe_Click(object sender, EventArgs e)
        {
            if (!CheckTrungNhom())
                return;
            //TaoDe();
            TaoDeThi(lstIDCauHoi);
        }

        public UcLoadTaoDeThi()
        {
            InitializeComponent();
        }

        private void btnReset_Click(object sender, EventArgs e)
        {
            ResetData();
        }

        private void ResetData()
        {
            richTextBox1.Text = string.Empty;
            lstIDCauHoi.Clear();
            lstIDCauHoiUsed.Clear();
            lstDiemDaChon.Clear();
            //lstNhomCau.Clear();
            foreach (DataGridViewRow row in dgvCauHoi.Rows)
            {
                DataGridViewCheckBoxCell chkCell = row.Cells["Chon"] as DataGridViewCheckBoxCell;
                if (chkCell != null)
                {
                    chkCell.Value = false;
                    row.Cells["Chon"].Value = false;
                }
            }
            lstNhomCauDaChon.Clear();
        }

        private void grpTimKiem_Click(object sender, EventArgs e)
        {

        }

        private void UcLoadTaoDeThi_Load(object sender, EventArgs e)
        {
            local = System.Windows.Forms.Application.StartupPath;
            dtListCauHoi = cHoiBll.LoadCauHoiTaoDeThi(idKhoa, idMonHoc, nhomCau, soLuongCau, _kieuLoad: kieuLoad, _maKhoa: maKhoa, _maMon: maMon);
            foreach (DataRow dr in dtListCauHoi.Rows)
            {
                int idThem = 0;
                idThem = Convert.ToInt32(dr["ID"]);
                lstIDCauHoi.Add(idThem);
            }
            lblDS.Text = "SỐ LƯỢNG CÂU " + lstIDCauHoi.Count().ToString();
            switch (kieuLoad)
            {
                case 0:
                    this.Text = "LOAD CÂU HỎI RANDOM";
                    TaoDe();
                    break;
                case 1:
                    this.Text = "LOAD CÂU HỎI LỰA CHỌN";
                    soLuongCau = 0;
                    lstIDCauHoi.Clear();
                    lstIDCauHoiUsed.Clear();
                    lstDiemDaChon.Clear();
                    lstNhomCau.Clear();
                    if (nhomCau != null && nhomCau != "")
                    {
                        string[] nhoms = nhomCau.Split(' ');
                        foreach (string s in nhoms)
                        {
                            if (s != null && s != "")
                                lstNhomCau.Add(s);

                        }
                    }


                    break;
            }
            if (kieuLoad == 1)
            {
                dtListCauHoi = cHoiBll.LoadCauHoiTaoDeThi(idKhoa, idMonHoc, nhomCau, soLuongCau, _kieuLoad: kieuLoad, _maKhoa: maKhoa, _maMon: maMon);
            }
            dgvCauHoi.DataSource = dtListCauHoi;
            dtCauTrucDe = cauTrucDeBus.LoadCauTrucDeThi(_id: 0, _maDe: cauTrucDeDto.MaDe);
        }
        private void TaoDe()
        {
            try
            {
                switch (kieuLoad)
                {
                    case 0:
                        break;
                    case 1:
                        if (tongDiemChon != 10)
                        {
                            MessageBox.Show("Tổng điểm = 10 .!!!");
                            return;
                        }
                        if (lstNhomCauDaChon.Count != lstNhomCau.Count)
                        {
                            MessageBox.Show($"Chọn câu hỏi đảm bảo mỗi nhóm 1 câu. Nhóm câu hỏi: {nhomCau} ");
                            return;
                        }
                        break;
                }
                //if (_lstIDCau != null && _lstIDCau.Count > 0)
                //{
                //    lstIDCauHoi = _lstIDCau;
                //}
                local = System.Windows.Forms.Application.StartupPath;
                clearFolder(local + @"\Trash\");
                KhoiTaoUrlRtf();
                string[] allRTFDocument = Directory.GetFiles(local + (@"\Trash"), "*.rtf");

                //allRTFDocument = allRTFDocument.Where(w => w != allRTFDocument[1]).ToArray();
                //allRTFDocument = allRTFDocument.Where(w => w != allRTFDocument[2]).ToArray();
                //allRTFDocument = allRTFDocument.Where(w => w != allRTFDocument[3]).ToArray();
                //allRTFDocument = allRTFDocument.Where(w => w != allRTFDocument[5]).ToArray();

                List<string> lstNEW = new List<string>();
                foreach (string s in allRTFDocument)
                {
                    int index = lstUrlRtf.IndexOf(s);
                    if (index >= 0)
                    {
                        lstNEW.Add(s);
                    }
                }
                allRTFDocument = lstNEW.ToArray();

                MergeRTF(allRTFDocument, local + @"\Trash\Final.rtf", true);
                object readOnly = false;
                object visiable = true;
                object save = false;
                object fileName = local + @"\Trash\Final.rtf";
                object newTemplate = false;
                object docType = 0;
                object missing = Type.Missing;
                Microsoft.Office.Interop.Word._Document document;
                Microsoft.Office.Interop.Word._Application application = new Microsoft.Office.Interop.Word.Application() { Visible = false };
                document = application.Documents.Open(ref fileName,
                ref missing, ref readOnly, ref missing, ref missing, ref missing,
                ref missing, ref missing, ref missing, ref missing, ref missing,
                ref visiable, ref missing, ref missing, ref missing, ref missing);
                document.ActiveWindow.Selection.WholeStory();
                document.ActiveWindow.Selection.Copy();
                IDataObject dataObject = Clipboard.GetDataObject();
                richTextBox1.Rtf = dataObject.GetData(DataFormats.Rtf).ToString();
                application.Quit(ref missing, ref missing, ref missing);
                isTaoDe = true;
            }
            catch (Exception ex)
            {

            }
        }
        private void ExportFile()
        {
            SaveFileDialog saveFileDialog1 = new SaveFileDialog();
            //saveFileDialog1.Filter = "JPeg Image|*.jpg|Bitmap Image|*.bmp|Gif Image|*.gif";
            saveFileDialog1.Title = "LƯU ĐỀ THI";
            saveFileDialog1.ShowDialog();
            if (saveFileDialog1.FileName != "")
            {
                string pathFile = local + @"\Trash\Final.rtf";
                var wordApp = new Microsoft.Office.Interop.Word.Application();
                var currentDoc = wordApp.Documents.Open(pathFile);
                string pathSave = saveFileDialog1.FileName + @".doc";
                currentDoc.SaveAs(pathSave, Microsoft.Office.Interop.Word.WdSaveFormat.wdFormatDocument97);
                MessageBox.Show("Đã lưu");
            }
        }

        private void dgvCauHoi_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void dgvCauHoi_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }



        private void dgvCauHoi_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 0)
            {
                dgvCauHoi.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = (dgvCauHoi.Rows[e.RowIndex].Cells[e.ColumnIndex].Value == null ? true : (!(bool)dgvCauHoi.Rows[e.RowIndex].Cells[e.ColumnIndex].Value));
                var nhomBoChon = dgvCauHoi.Rows[e.RowIndex].Cells[2].Value;

                if ((Boolean)dgvCauHoi.Rows[e.RowIndex].Cells[e.ColumnIndex].Value == false)
                {
                    lstNhomCauSelect.Remove(nhomBoChon.ToString());
                }

                var nhomCauDaChon = "";
                foreach (string s in lstNhomCauSelect)
                {
                    nhomCauDaChon = $"{nhomCauDaChon} {s}";
                }
                lblNhomDaChon.Text = $"- Nhóm đã chọn: {nhomCauDaChon}";
            }
        }

        private void dgvCauHoi_CellClick_2(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void dgvCauHoi_CellValueChanged_2(object sender, DataGridViewCellEventArgs e)
        {

            if (e.RowIndex < 0 || e.ColumnIndex < 0)
                return;

            if (dgvCauHoi.Columns[e.ColumnIndex].Name != "Chon")
                return;

            var row = dgvCauHoi.Rows[e.RowIndex];

            bool isChecked = false;
            var val = row.Cells["Chon"].Value;

            if (val != null)
                isChecked = (bool)val;

            int id = Convert.ToInt32(row.Cells["ID"].Value);
            int diem = Convert.ToInt32(row.Cells["Diem"].Value);
            string nhom = row.Cells["NhomCauHoi"].Value?.ToString();

            if (isChecked)
            {
                // ✅ thêm nếu chưa có
                if (lstIDCauHoi.Add(id))
                {
                    tongDiemChon += diem;
                }

                if (!string.IsNullOrEmpty(nhom))
                {
                    lstNhomCauDaChon.Add(nhom);
                }
            }
            else
            {
                // ✅ bỏ chọn
                if (lstIDCauHoi.Remove(id))
                {
                    tongDiemChon -= diem;
                }

                if (!string.IsNullOrEmpty(nhom))
                {
                    lstNhomCauDaChon.Remove(nhom);
                }
            }

            UpdateUI();

        }

        private void UpdateUI()
        {
            lblTongDiemChon.Text = $"- Tổng điểm: {tongDiemChon}";

            string nhom = string.Join(" ", lstNhomCauDaChon);
            lblNhomDaChon.Text = $"- Nhóm đã chọn: {nhom}";
        }

        private void btnBack_Click(object sender, EventArgs e)
        {

        }

        private void btnXuatWord_Click(object sender, EventArgs e)
        {
            //ExportToWord(richTextBox1);
            string rtfFilePath = Path.ChangeExtension(tempDocxPath, ".rtf");

            if (File.Exists(rtfFilePath))
            {
                ExportRtfToDocx(rtfFilePath);
            }
            else
            {
                MessageBox.Show("Không tìm thấy dữ liệu đề thi để xuất!");
            }
        }

        private void ExportRtfToDocx(string rtfPath)
        {
            if (!File.Exists(rtfPath)) return;

            var wordApp = new Microsoft.Office.Interop.Word.Application();

            try
            {
                // 1. Tạo một tài liệu Word mới TRỐNG (Document1)
                var newDoc = wordApp.Documents.Add();

                // 2. Chèn nội dung từ file RTF vào tài liệu mới này
                // Lệnh InsertFile sẽ đọc dữ liệu và nhúng thẳng vào Document1
                newDoc.Range().InsertFile(rtfPath);
                float maxSizePoints = 187.5f; ;

                foreach (Microsoft.Office.Interop.Word.InlineShape shape in newDoc.InlineShapes)
                {
                    // Tính toán tỉ lệ để không làm méo ảnh
                    float ratio = (float)shape.Width / (float)shape.Height;

                    if (shape.Width > maxSizePoints || shape.Height > maxSizePoints)
                    {
                        if (shape.Width > shape.Height)
                        {
                            shape.Width = maxSizePoints;
                            shape.Height = maxSizePoints / ratio;
                        }
                        else
                        {
                            shape.Height = maxSizePoints;
                            shape.Width = maxSizePoints * ratio;
                        }
                    }

                    // Căn giữa ảnh
                    shape.Range.ParagraphFormat.Alignment = Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphCenter;
                }
                // 3. Hiện Word lên
                wordApp.Visible = true;
                wordApp.Activate();

                // 4. Giải phóng RichTextBox và XÓA FILE RTF NGAY LẬP TỨC
                // Vì Word đã đọc xong và copy nội dung vào bộ nhớ của nó, nó không giữ file RTF nữa
                richTextBox1.Clear();
                XoaFileTam(rtfPath);
                XoaFileTam(tempDocxPath);

                MessageBox.Show("Đã tạo đề thi thành công! Hãy nhấn Save trong Word để lưu lại.");
            }
            catch (Exception ex)
            {
                wordApp.Quit();
                MessageBox.Show("Lỗi: " + ex.Message);
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
            }
        }



        private void btnLuu_Click(object sender, EventArgs e)
        {
            Boolean isSua = false;
            if (cauTrucDeDto == null)
                return;

            if (lstIDCauHoi.Count > 0)
            {
                foreach (int idCau in lstIDCauHoi)
                {
                    if (idCau != null && idCau > 0)
                        arrIDCauHoi = $"{arrIDCauHoi};{idCau.ToString()}";
                }
            }
            cauTrucDeDto.IDCauChons = arrIDCauHoi;

            dtCauTrucDe = cauTrucDeBus.LoadCauTrucDeThi(_id: idCauTruDeThi, _maDe: cauTrucDeDto.MaDe);
            if (dtCauTrucDe != null && dtCauTrucDe.Rows.Count > 0)
            {
                isSua = true;
                cauTrucDeDto.ID = idCauTruDeThi;
            }
            idCauTruDeThi = cauTrucDeBus.ThaoTacCauTrucDeThi_Store(cauTrucDeDto, _isSua: isSua);
            MessageBox.Show("Đã lưu");
        }

        private void lblTongDiemChon_Click(object sender, EventArgs e)
        {

        }

        private void clearFolder(string FolderName)
        {
            try
            {
                DirectoryInfo dir = new DirectoryInfo(FolderName);
                foreach (FileInfo fi in dir.GetFiles())
                {
                    fi.Delete();
                }
                foreach (DirectoryInfo di in dir.GetDirectories())
                {
                    clearFolder(di.FullName);
                    di.Delete();
                }
            }
            catch (Exception ex)
            {

            }
        }

        public static void MergeRTF(string[] filesToMerge, string outputFilename, bool insertPageBreaks)
        {
            object missing = System.Type.Missing;
            object pageBreak = Microsoft.Office.Interop.Word.WdBreakType.wdSectionBreakNextPage;
            object outputFile = outputFilename;
            Microsoft.Office.Interop.Word._Application wordApplication = new Microsoft.Office.Interop.Word.Application();
            try
            {
                Microsoft.Office.Interop.Word.Document wordDocument = wordApplication.Documents.Add(
                                                ref missing
                                            , ref missing
                                            , ref missing
                                            , ref missing);
                Microsoft.Office.Interop.Word.Selection selection = wordApplication.Selection;
                int documentCount = filesToMerge.Length;
                int breakStop = 0;
                foreach (string file in filesToMerge)
                {
                    breakStop++;
                    selection.InsertFile(file, ref missing, ref missing, ref missing, ref missing);
                    if (insertPageBreaks && breakStop != documentCount)
                    {
                        selection.InsertBreak(ref pageBreak);
                    }
                }
                wordDocument.SaveAs(
                            ref outputFile
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing
                            , ref missing);
                wordDocument = null;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                wordApplication.Quit(ref missing, ref missing, ref missing);
            }
        }
        private void ChonCauHoi()
        {
            tongDiemChon = 0;
            for (int i = 0; i <= dgvCauHoi.Rows.Count - 1; i++)
            {
                bool rowAlreadyExist = false, checkedCell = false;
                var check = dgvCauHoi.Rows[i].Cells["Chon"].Value;
                if (check != null)
                {
                    checkedCell = (bool)dgvCauHoi.Rows[i].Cells["Chon"].Value;
                }
                DataGridViewRow row = dgvCauHoi.Rows[i];
                if (checkedCell)
                {
                    int id = Convert.ToInt32(row.Cells["ID"].Value.ToString());
                    int diem = Convert.ToInt32(row.Cells["Diem"].Value.ToString());
                    var findID = lstIDCauHoiUsed.Find(s => s == id);
                    lstDiemDaChon.Add(diem);
                    if (findID == 0)
                        lstIDCauHoi.Add((id));
                    tongDiemChon = tongDiemChon + diem;

                }
                else
                {
                    //var nhomCau = row.Cells["NhomCauHoi"].Value.ToString();
                    //if (nhomCau != null && nhomCau != "")
                    //    lstNhomCauDaChon.Remove(nhomCau);
                }
            }

            Boolean checkedCell2 = false;
            int index = dgvCauHoi.CurrentCell.RowIndex;
            var check2 = dgvCauHoi.Rows[index].Cells[0].Value;

            if (check2 != null)
            {
                checkedCell2 = (bool)dgvCauHoi.Rows[index].Cells[0].Value;
            }
            DataGridViewRow row2 = dgvCauHoi.Rows[index];
            var nhomCau = row2.Cells["NhomCauHoi"].Value.ToString();
            if (checkedCell2)
            {
                var fNhom = lstNhomCauDaChon.Find(s => s == nhomCau);
                lstNhomCauDaChon.Add(nhomCau);
            }
            else
            {
                /*if (nhomCau != null && nhomCau != "")
                    lstNhomCauDaChon.RemoveAt(index);*/
                if (nhomCau != null && nhomCau != "")
                {
                    index = lstNhomCauDaChon.IndexOf(nhomCau);
                    if (index >= 0)
                    {
                        lstNhomCauDaChon.RemoveAt(index);
                    }
                }
            }


            if (lstIDCauHoi.Count > 0)
            {
                lstIDCauHoiUsed.AddRange(lstIDCauHoi);
            }
            lblTongDiemChon.Text = $"- Tổng điểm: {tongDiemChon}";

            var nhomCauDaChon = "";
            /*foreach (string s in lstNhomCauSelect)
            {
                nhomCauDaChon = $"{nhomCauDaChon} {s}";
            }
            lblNhomDaChon.Text = $"- Nhóm đã chọn: {nhomCauDaChon}";*/
            foreach (string s in lstNhomCauDaChon)
            {
                nhomCauDaChon = $"{nhomCauDaChon} {s}";
            }
            lblNhomDaChon.Text = $"- Nhóm đã chọn: {nhomCauDaChon}";
        }
        private void KhoiTaoUrlRtf()
        {
            try
            {
                KhoiTaoUrlHeader();

                using (SqlConnection conn = new SqlConnection(ServerShareDto.connect))
                {
                    conn.Open();

                    if (lstIDCauHoi.Count == 0)
                        return;

                    string ids = string.Join(",", lstIDCauHoi);

                    string query = $"SELECT ID, NoiDung, Diem FROM TblCauHoi WHERE ID IN ({ids})";

                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        int i = 0;

                        while (reader.Read())
                        {
                            int id = Convert.ToInt32(reader["ID"]);
                            int diem = Convert.ToInt32(reader["Diem"]);

                            if (reader["NoiDung"] != DBNull.Value)
                            {
                                byte[] buffer = (byte[])reader["NoiDung"];

                                string fName = Path.Combine(local, "Trash", $"rtf{id}.rtf");

                                File.WriteAllBytes(fName, buffer);

                                urlRtf = fName;

                                urlRtf = AppendFormattedText(
                                    _pathFile: urlRtf,
                                    text: "Câu",
                                    _stt: i,
                                    _diem: diem,
                                    Color.Red,
                                    isBold: true,
                                    alignment: HorizontalAlignment.Left
                                );

                                if (!string.IsNullOrEmpty(urlRtf))
                                    lstUrlRtf.Add(urlRtf);
                                else
                                    MessageBox.Show("Chưa lưu được file!");

                                i++;
                            }
                        }
                    }
                }

                KhoiTaoUrlFooter();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
        private void KhoiTaoUrlHeader()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(ServerShareDto.connect))
                {
                    conn.Open();

                    string selQuery = $" select NoiDungHeader from TblPhuongAnRaDe where ISNULL(Huy,0)=0 and MaPA='{maPA}' ";
                    using (SqlCommand cmd = new SqlCommand(selQuery, conn))
                    {
                        string nameRtf = "";
                        object oBuffer = cmd.ExecuteScalar();
                        if (oBuffer != DBNull.Value)
                        {
                            byte[] buffer = (byte[])oBuffer;
                            string fName = local + @"\Trash\001rtf_header.rtf";
                            System.IO.File.WriteAllBytes(fName, buffer);
                        }
                    }
                    urlRtf = local + @"\Trash\001rtf_header.rtf";
                    urlRtf = AppendFormattedText(_pathFile: urlRtf, text: cauTrucDeDto.MaDe, _stt: 0, _diem: 0, Color.Black, isBold: true, alignment: HorizontalAlignment.Center, _tenMaDe: cauTrucDeDto.MaDe, _tenDeThi: cauTrucDeDto.TenDe);
                    lstUrlRtf.Add(urlRtf);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
        private void KhoiTaoUrlFooter()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(ServerShareDto.connect))
                {
                    conn.Open();

                    string selQuery = $" select NoiDungFooter from TblPhuongAnRaDe where ISNULL(Huy,0)=0 and MaPA='{maPA}' ";
                    using (SqlCommand cmd = new SqlCommand(selQuery, conn))
                    {
                        string nameRtf = "";
                        object oBuffer = cmd.ExecuteScalar();
                        if (oBuffer != DBNull.Value)
                        {
                            byte[] buffer = (byte[])oBuffer;
                            string fName = local + @"\Trash\zzzrtf_NoiDungFooter.rtf";
                            System.IO.File.WriteAllBytes(fName, buffer);
                        }
                    }
                    urlRtf = local + @"\Trash\zzzrtf_NoiDungFooter.rtf";
                    lstUrlRtf.Add(urlRtf);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
        //private string AppendFormattedText(string _pathFile = "", string text = "", int _stt = 1, int _diem = 0, Color textColour = default(Color), Boolean isBold = false, HorizontalAlignment alignment = HorizontalAlignment.Left)
        //{
        //    try
        //    {
        //        RichTextBox rtb = new RichTextBox();

        //        object readOnly = false;
        //        object visiable = true;
        //        object save = false;
        //        object fileName = _pathFile;
        //        object newTemplate = false;
        //        object docType = 0;
        //        object missing = Type.Missing;
        //        Microsoft.Office.Interop.Word._Document document;
        //        Microsoft.Office.Interop.Word._Application application = new Microsoft.Office.Interop.Word.Application() { Visible = false };
        //        document = application.Documents.Open(ref fileName,
        //        ref missing, ref readOnly, ref missing, ref missing, ref missing,
        //        ref missing, ref missing, ref missing, ref missing, ref missing,
        //        ref visiable, ref missing, ref missing, ref missing, ref missing);
        //        document.ActiveWindow.Selection.WholeStory();
        //        document.ActiveWindow.Selection.Copy();
        //        IDataObject dataObject = Clipboard.GetDataObject();
        //        rtb.Rtf = dataObject.GetData(DataFormats.Rtf).ToString();
        //        application.Quit(ref missing, ref missing, ref missing);

        //        //rtb.LoadFile(_pathFile);

        //        int start = rtb.TextLength;
        //        rtb.AppendText("\r\n");
        //        int end = rtb.TextLength; // now longer by length of appended text

        //        // Select text that was appended
        //        rtb.Select(start, end - start);

        //        #region Apply Formatting
        //        rtb.SelectionColor = textColour;
        //        rtb.SelectionAlignment = alignment;
        //        rtb.SelectionFont = new System.Drawing.Font(
        //             rtb.SelectionFont.FontFamily,
        //             rtb.SelectionFont.Size,
        //             (isBold ? FontStyle.Bold : FontStyle.Regular));
        //        #endregion

        //        // Unselect text
        //        rtb.SelectionLength = 0;

        //        rtb.SelectionStart = 0;
        //        rtb.SelectionLength = 0;
        //        rtb.SelectedText = $"{text} {_stt + 1} ({_diem} điểm) \r\n ";

        //        string result = "";
        //        string newPath = _pathFile.Replace(".rtf", "") + "_2.rtf";
        //        rtb.SaveFile(newPath, RichTextBoxStreamType.RichText);
        //        if (File.Exists(newPath))
        //            result = _pathFile;
        //        else
        //            result = "";

        //        return result;
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show("AppendFormattedText() " + ex.ToString());
        //        return "";
        //    }
        //}
        private string AppendFormattedText(string _pathFile = "", string text = "", int _stt = 1, int _diem = 0, Color textColour = default(Color), Boolean isBold = false, HorizontalAlignment alignment = HorizontalAlignment.Left, string _tenMaDe = "", string _tenDeThi = "")
        {
            try
            {
                RichTextBox rtb = new RichTextBox();

                object readOnly = false;
                object visiable = true;
                object save = false;
                object fileName = _pathFile;
                object newTemplate = false;
                object docType = 0;
                object missing = Type.Missing;
                Microsoft.Office.Interop.Word._Document document;
                Microsoft.Office.Interop.Word._Application application = new Microsoft.Office.Interop.Word.Application() { Visible = false };
                document = application.Documents.Open(ref fileName,
                ref missing, ref readOnly, ref missing, ref missing, ref missing,
                ref missing, ref missing, ref missing, ref missing, ref missing,
                ref visiable, ref missing, ref missing, ref missing, ref missing);
                document.ActiveWindow.Selection.WholeStory();
                document.ActiveWindow.Selection.Copy();
                IDataObject dataObject = Clipboard.GetDataObject();
                rtb.Rtf = dataObject.GetData(DataFormats.Rtf).ToString();
                application.Quit(ref missing, ref missing, ref missing);

                //rtb.LoadFile(_pathFile);
                if (_tenMaDe != "")
                {
                    int start = rtb.TextLength;
                    rtb.AppendText($"\n{_tenDeThi} - Mã đề {_tenMaDe}\r");
                    int end = rtb.TextLength; // now longer by length of appended text

                    // Select text that was appended
                    rtb.Select(start, end - start);

                    #region Apply Formatting
                    rtb.SelectionColor = textColour;
                    rtb.SelectionAlignment = alignment;
                    rtb.SelectionFont = new System.Drawing.Font(
                         rtb.SelectionFont.FontFamily,
                         rtb.SelectionFont.Size,
                         (isBold ? FontStyle.Bold : FontStyle.Regular));
                    #endregion
                }

                // Unselect text

                if (_tenMaDe == "")
                {
                    rtb.SelectionLength = 0;

                    rtb.SelectionStart = 0;
                    rtb.SelectionLength = 0;
                    rtb.SelectedText = $"{text} {_stt + 1} ({_diem} điểm) \r\n ";
                }


                string result = "";
                string newPath = _pathFile.Replace(".rtf", "") + "_2.rtf";
                rtb.SaveFile(newPath, RichTextBoxStreamType.RichText);
                if (File.Exists(newPath))
                    result = newPath;
                else
                    result = _pathFile;

                return result;
            }
            catch (Exception ex)
            {
                MessageBox.Show("AppendFormattedText() " + ex.ToString());
                return "";
            }
        }

        private void dgvCauHoi_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (dgvCauHoi.IsCurrentCellDirty)
            {
                dgvCauHoi.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }

        private Boolean CheckTrungNhom()
        {
            if (lstNhomCauDaChon.Count == 0)
                return false;
            List<string> lstCheck = new List<string>();
            foreach (string s in lstNhomCauDaChon)
            {
                int dem = lstNhomCauDaChon.Count(x => x == s);
                if (dem > 1)
                {
                    MessageBox.Show("Mỗi nhóm câu chỉ chọn 1 câu.Vui lòng chọn lại!!!");
                    ResetData();
                    return false;
                }
                else
                {
                    lstCheck.Add(s);
                }
            }
            if (lstCheck.Count < 3)
            {
                MessageBox.Show("Chọn đủ số nhóm câu.Vui lòng chọn lại!!!");
                ResetData();
                return false;
            }
            return true;
        }

        public void TaoDeThi(HashSet<int> danhSachIdCauHoi)
        {
            // Tạo đường dẫn file tạm ngay từ đầu
            string tempDocx = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".docx");
            this.tempDocxPath = tempDocx;
            this.tempRtfPath = Path.ChangeExtension(tempDocx, ".rtf");
            // Tạo file docx trực tiếp trên ổ cứng để tránh lỗi MemoryStream
            using (WordprocessingDocument wordDoc = WordprocessingDocument.Create(tempDocx, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = wordDoc.AddMainDocumentPart();
                mainPart.Document = new Document(new Body());
                Body body = mainPart.Document.Body;

                string rootPath = $@"{Utility.rootPath}\Data";
                string imgPath = rootPath.Replace("\\", "/");
                int stt = 1;
                foreach (int id in danhSachIdCauHoi) // Đổi sang int cho khớp với List<int>
                {
                    string htmlContent = cHoiBll.GetNoiDungCauHoiHtml(id);
                    double diemSo = cHoiBll.GetDiemCuaCauHoi(id, idMonHoc);
                    if (!string.IsNullOrWhiteSpace(htmlContent))
                    {
                        string headerCauHoi = $"<p><b>Câu {stt} ({diemSo.ToString("0.#")} điểm):</b></p>";

                        string htmlWithBase64 = ConvertImagesToBase64(htmlContent, rootPath);
                        string cleanHtml = Regex.Replace(htmlWithBase64, @"class=\""docx-.*?\""", "");
                        cleanHtml = Regex.Replace(cleanHtml, @"(<img\s+[^>]*?)\s+style\s*=\s*""[^""]*""", "$1", RegexOptions.IgnoreCase);

                        string fullHtml = $@"
                            <html>
                            <head>
                                <meta http-equiv='Content-Type' content='text/html; charset=utf-8'>
                                <style>
                                    body, div, p, span {{ 
                                        font-family: 'Times New Roman' !important; 
                                        font-size: 13pt; 
                                        line-height: 1.5;
                                    }}
                                    img {{
                                        display: block;      
                                        margin-left: auto;      
                                        margin-right: auto;     
                                        width: auto !important;
                                        height: auto !important;
                                        max-width: 150px !important;
                                        max-height: 150px !important;
                                    }}
                                </style>
                            </head>
                            <body>
                                <div style='font-family: ""Times New Roman"";'>
                                    {headerCauHoi} 
                                    <div>
                                        {cleanHtml}
                                    </div>
                                </div>
                            </body>
                            </html>";

                        InsertHtml(mainPart, body, fullHtml);

                        body.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                            new DocumentFormat.OpenXml.Wordprocessing.Run(
                                new DocumentFormat.OpenXml.Wordprocessing.Break())
                        ));
                        stt++;
                    }
                }
                mainPart.Document.Save();
            } // Kết thúc using này thì file Docx mới thực sự "xong"
              // Đường dẫn template
            string headerPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Templates", "header.rtf");
            string footerPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Templates", "footer.rtf");

            // Gọi hàm Convert và truyền thêm Header/Footer
            ConvertDocxToRtf(tempDocx, headerPath, footerPath);
        }

        private string FixImagePath(string htmlContent, string rootPath)
        {
            if (string.IsNullOrWhiteSpace(htmlContent))
                return htmlContent;

            string imgPath = rootPath.Replace("\\", "/");

            // chuyển src="Images/abc.png"
            htmlContent = htmlContent.Replace(
                "src=\"Images/",
                $"src=\"file:///{imgPath}Images/");

            return htmlContent;
        }
        private void InsertHtml(MainDocumentPart mainPart, Body body, string html)
        {
            string altChunkId = "AltChunkId" + Guid.NewGuid().ToString("N");

            // tạo phần HTML
            AlternativeFormatImportPart chunk =
                mainPart.AddAlternativeFormatImportPart(
                    AlternativeFormatImportPartType.Html,
                    altChunkId);

            using (StreamWriter writer = new StreamWriter(chunk.GetStream()))
            {
                writer.Write(html);
            }

            // chèn HTML vào body
            AltChunk altChunk = new AltChunk();
            altChunk.Id = altChunkId;

            body.Append(altChunk);
        }
        private void ConvertDocxToRtf(string docxPath)
        {
            var word = new Microsoft.Office.Interop.Word.Application();
            word.Visible = false;

            try
            {
                // Mở file docx
                var doc = word.Documents.Open(docxPath);

                string rtfPath = Path.ChangeExtension(docxPath, ".rtf");

                // Lưu dưới dạng RTF
                doc.SaveAs2(rtfPath, Microsoft.Office.Interop.Word.WdSaveFormat.wdFormatRTF);
                doc.Close();

                // Load vào RichTextBox
                richTextBox1.LoadFile(rtfPath);

                // Xóa file tạm sau khi dùng xong (tùy chọn)
                // File.Delete(docxPath);
                // File.Delete(rtfPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi chuyển đổi: " + ex.Message);
            }
            finally
            {
                word.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
            }
        }

        private string ConvertImagesToBase64(string html, string rootPath)
        {
            HtmlAgilityPack.HtmlDocument doc = new HtmlAgilityPack.HtmlDocument();
            doc.LoadHtml(html);
            var nodes = doc.DocumentNode.SelectNodes("//img");

            if (nodes != null)
            {
                foreach (var img in nodes)
                {
                    string src = img.GetAttributeValue("src", "");
                    // Lấy tên file ảnh (ví dụ: img_5c420c64.jpeg)
                    string fileName = Path.GetFileName(src);
                    string fullPath = Path.Combine(rootPath, "Images", fileName);

                    if (File.Exists(fullPath))
                    {
                        byte[] imageArray = File.ReadAllBytes(fullPath);
                        string base64ImageRepresentation = Convert.ToBase64String(imageArray);
                        string extension = Path.GetExtension(fullPath).Replace(".", "");

                        // Thay thế src cũ bằng mã Base64
                        img.SetAttributeValue("src", $"data:image/{extension};base64,{base64ImageRepresentation}");
                    }
                    img.Attributes.Remove("alt");
                    img.Attributes.Remove("title");
                }
            }
            return doc.DocumentNode.OuterHtml;
        }

        private void ConvertDocxToRtf(string docxPath, string headerRtf, string footerRtf)
        {
            var word = new Microsoft.Office.Interop.Word.Application();
            word.Visible = false;

            try
            {
                var doc = word.Documents.Open(docxPath);

                // 1. Chèn Header
                if (File.Exists(headerRtf))
                {
                    var rngH = doc.Range(0, 0);
                    rngH.InsertFile(headerRtf);
                    rngH.InsertAfter("\n");
                }

                if (doc.Bookmarks.Exists("MA_DE"))
                {
                    var bookmarkMaDe = doc.Bookmarks.get_Item("MA_DE");
                    bookmarkMaDe.Range.Text = cauTrucDeDto.MaDe ?? "";
                }
                if (doc.Bookmarks.Exists("DE_THI"))
                {
                    var bookmarkTenDe = doc.Bookmarks.get_Item("DE_THI");
                    bookmarkTenDe.Range.Text = cauTrucDeDto.TenDe ?? "Đề thi";
                }

                // 2. Chèn Footer
                if (File.Exists(footerRtf))
                {
                    // 1. Lấy vị trí cuối cùng của văn bản
                    var rngF = doc.Range(doc.Content.End - 1, doc.Content.End - 1);

                    // 2. Chèn 2 dấu xuống dòng để tạo khoảng cách an toàn với nội dung trên
                    rngF.InsertBefore("\r\n\r\n");

                    // 3. Di chuyển con trỏ xuống sau các dấu xuống dòng vừa tạo
                    rngF.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd);

                    // 4. Chèn file Footer
                    rngF.InsertFile(footerRtf);
                }


                float maxSizePoints = 187.5f;

                foreach (Microsoft.Office.Interop.Word.InlineShape shape in doc.InlineShapes)
                {
                    shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoTrue;

                    if (shape.Width > maxSizePoints || shape.Height > maxSizePoints)
                    {
                        if (shape.Width > shape.Height)
                            shape.Width = maxSizePoints;
                        else
                            shape.Height = maxSizePoints;
                    }

                    // Căn giữa ảnh
                    shape.Range.ParagraphFormat.Alignment = Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphCenter;
                }
                // --- BƯỚC QUAN TRỌNG: ÉP FONT TOÀN BỘ ĐỀ THI ---
                var allRange = doc.Content;
                allRange.Font.Name = "Times New Roman";
                allRange.Font.Size = 13;

                // Loại bỏ các khoảng cách thừa do Word tự thêm (Spacing)
                allRange.ParagraphFormat.SpaceAfter = 0;
                allRange.ParagraphFormat.SpaceBefore = 0;

                string rtfPath = Path.ChangeExtension(docxPath, ".rtf");
                doc.SaveAs2(rtfPath, Microsoft.Office.Interop.Word.WdSaveFormat.wdFormatRTF);
                doc.Close();

                // 3. Hiển thị lên RichTextBox
                richTextBox1.LoadFile(rtfPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi định dạng: " + ex.Message);
            }
            finally
            {
                word.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
            }
        }

        private void XoaFileTam(string filePath)
        {
            try
            {
                if (!string.IsNullOrEmpty(filePath) && File.Exists(filePath))
                {
                    File.Delete(filePath);
                }
            }
            catch
            {
                // Không làm gì cả, file sẽ được dọn dẹp lúc đóng Form
            }
        }
    }
}
