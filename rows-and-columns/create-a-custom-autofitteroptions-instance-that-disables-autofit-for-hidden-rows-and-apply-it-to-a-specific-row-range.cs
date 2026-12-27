using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitHiddenRowsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate rows with sample data
                // Row 0 (visible)
                worksheet.Cells["A1"].PutValue("Visible Row - Short");
                worksheet.Cells["B1"].PutValue("Visible Row - Some longer text that may require column autofit");

                // Row 1 (hidden)
                worksheet.Cells["A2"].PutValue("Hidden Row - This text is quite long and should not affect autofit");
                worksheet.Cells["B2"].PutValue("Hidden Row - Another long piece of text");
                // Hide the second row (index 1)
                worksheet.Cells.Rows[1].IsHidden = true;

                // Row 2 (visible)
                worksheet.Cells["A3"].PutValue("Visible Row 2 - Multi-line\nLine2\nLine3");
                worksheet.Cells["B3"].PutValue(12345.6789);

                // Define the range of rows to autofit (rows 0 through 2)
                int startRow = 0;
                int endRow = 2;

                // Create AutoFitterOptions and disable autofit for hidden rows
                AutoFitterOptions options = new AutoFitterOptions
                {
                    // When IgnoreHidden is true, hidden rows are ignored during autofit calculations
                    IgnoreHidden = true,
                    AutoFitMergedCellsType = AutoFitMergedCellsType.EachLine,
                    OnlyAuto = false
                };

                // Apply autofit to the specified row range with the custom options
                worksheet.AutoFitRows(startRow, endRow, options);

                // Save the workbook to the desktop (or any writable location)
                string outputPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                    "AutoFitRows_HiddenRowsDemo.xlsx");

                // Ensure the directory exists before saving
                string? outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("Rows 0-2 have been autofitted, hidden rows were excluded from the calculation.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}