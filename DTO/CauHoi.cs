using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace DTO
{
    public class CauHoi
    {
        private string NhomCauHoi;
        private int IDMonHoc;
        private string FilePath;
        private byte NoiDung;
        private string NoiDungHtml;

        public CauHoi(string nhomCauHoi, int iDMonHoc, string filePath)
        {
            NhomCauHoi = nhomCauHoi;
            IDMonHoc = iDMonHoc;
            FilePath = filePath;
        }

        public CauHoi(string nhomCauHoi, byte noiDung, int iDMonHoc, string filePath)
        {
            NhomCauHoi = nhomCauHoi;
            NoiDung = noiDung;
            IDMonHoc = iDMonHoc;
            FilePath = filePath;
        }

        public string NhomCauHoi1 { get => NhomCauHoi; set => NhomCauHoi = value; }
        public int IDMonHoc1 { get => IDMonHoc; set => IDMonHoc = value; }
        public string FilePath1 { get => FilePath; set => FilePath = value; }
        public byte NoiDung1 { get => NoiDung; set => NoiDung = value; }
        public string NoiDungHtml1 { get => NoiDungHtml; set => NoiDungHtml = value; }
    }
    public class CauHoiImport
    {
        public string Html { get; set; }
        public List<ImageInfo> Images { get; set; } = new List<ImageInfo>();
    }

    public class ImageInfo
    {
        public string Path { get; set; }
        public int Order { get; set; }
    }
    public class QuestionResult
    {
        public string MaCauHoi { get; set; }
        public string NoiDungHtml { get; set; }
        public double TuongDongNguNghiaPhanTram { get; set; }
        public string MucDoTuongDong { get; set; }
        public string TieuChiDanhGia { get; set; }
    }

    public class RootObject
    {
        public int InputQuestionIndex { get; set; }
        public string InputQuestionText { get; set; }
        public List<QuestionResult> Results { get; set; }
    }
}
