using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Text;
using OfficeOpenXml; // Import thư viện EPPlus

class Program
{
    static void Main()
    {
        Console.OutputEncoding = Encoding.UTF8;
        string folderPath = @"C:\Users\Sokund\OneDrive\Desktop\ABC"; // Đường dẫn thư mục chứa CSV
        List<string> maDanhSach = new List<string> { "DT0404PCE03", "DT0604SCE05", "DT0406PCE03", "DT0606SCE05", "DT0412PACE07", "DT0412PBCE07", "DT0412PCCE07", "DT0412PDCE07", "DT0612SACE05", "DT0612SBCE05", "DT0612SCCE05", "DT0612SDCE05", "DT0602SCE05", "DT0402PCE03", "DT0402PE005", "DT0408PACE01", "DT0408PBCE01", "DT0408PCCE01", "DT0608SACE05", "DT0608SBCE05", "DT0608SCCE05", "DT0403PCE03", "DT0603SCE14" }; // Danh sách mã cần tìm
        string outputExcelPath = @"C:\Users\Sokund\OneDrive\Desktop\KetQua.xlsx"; // File Excel xuất ra

        string[] csvFiles = Directory.GetFiles(folderPath, "*.csv"); // Lấy tất cả file CSV

        if (csvFiles.Length == 0)
        {
            Console.WriteLine("Không tìm thấy file CSV nào.");
            return;
        }

        Dictionary<string, HashSet<string>> ketQua = new Dictionary<string, HashSet<string>>();

        foreach (string ma in maDanhSach)
        {
            ketQua[ma] = new HashSet<string>();

            foreach (string filePath in csvFiles)
            {
                if (FileContainsMa(filePath, ma))
                {
                    ketQua[ma].Add(Path.GetFileName(filePath));
                }
            }
        }

        // Xuất kết quả ra file Excel với từng mã là 1 cột
        ExportToExcel(ketQua, csvFiles, maDanhSach, outputExcelPath);
        Console.WriteLine($"✅ Kết quả đã được lưu vào file Excel: {outputExcelPath}");
    }

    static bool FileContainsMa(string filePath, string ma)
    {
        try
        {
            using (var reader = new StreamReader(filePath, Encoding.UTF8))
            {
                while (!reader.EndOfStream)
                {
                    string line = reader.ReadLine();
                    if (line.Contains(ma)) // Kiểm tra xem dòng có chứa mã không
                    {
                        return true;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"❌ Lỗi khi đọc file {Path.GetFileName(filePath)}: {ex.Message}");
        }
        return false;
    }

    static void ExportToExcel(Dictionary<string, HashSet<string>> data, string[] csvFiles, List<string> maDanhSach, string filePath)
    {
        ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

        using (var package = new ExcelPackage())
        {
            var worksheet = package.Workbook.Worksheets.Add("Kết Quả");

            // Ghi tiêu đề (Hàng 1)
            worksheet.Cells[1, 1].Value = "File CSV";
            for (int i = 0; i < maDanhSach.Count; i++)
            {
                worksheet.Cells[1, i + 2].Value = maDanhSach[i];
            }

            // Ghi dữ liệu từ hàng 2 trở đi
            int row = 2;
            foreach (string fileName in csvFiles.Select(Path.GetFileName))
            {
                worksheet.Cells[row, 1].Value = fileName; // Cột 1: Tên file

                for (int col = 0; col < maDanhSach.Count; col++)
                {
                    string ma = maDanhSach[col];
                    worksheet.Cells[row, col + 2].Value = data[ma].Contains(fileName) ? "✅" : ""; // Checkmark nếu file chứa mã
                }

                row++;
            }

            // Lưu file Excel
            FileInfo excelFile = new FileInfo(filePath);
            package.SaveAs(excelFile);
        }
    }
}
