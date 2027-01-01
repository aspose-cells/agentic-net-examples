using System;
using Aspose.Cells;

namespace AsposeCellsPageOrientationAndFreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // ------------------------------------------------------------
                // 1. Set a custom page orientation for the worksheet.
                // ------------------------------------------------------------
                worksheet.PageSetup.Orientation = PageOrientationType.Landscape;
                worksheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                worksheet.PageSetup.LeftMargin = 0.5;
                worksheet.PageSetup.RightMargin = 0.5;
                worksheet.PageSetup.TopMargin = 0.75;
                worksheet.PageSetup.BottomMargin = 0.75;

                // ------------------------------------------------------------
                // 2. Freeze header rows so they stay visible when scrolling.
                // ------------------------------------------------------------
                // Freeze panes at cell A2 (freeze the first row)
                // Overload: FreezePanes(string cellName, int freezedRows, int freezedColumns)
                worksheet.FreezePanes("A2", 1, 0);

                // ------------------------------------------------------------
                // Populate some sample data to visualize the effect.
                // ------------------------------------------------------------
                // Create a bold style for header cells
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;

                // Header row
                for (int col = 0; col < 10; col++)
                {
                    worksheet.Cells[0, col].PutValue($"Header {col + 1}");
                    worksheet.Cells[0, col].SetStyle(headerStyle);
                }

                // Data rows
                for (int row = 1; row <= 50; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        worksheet.Cells[row, col].PutValue($"R{row}C{col + 1}");
                    }
                }

                // Adjust column widths for better readability
                worksheet.AutoFitColumns();

                // ------------------------------------------------------------
                // Save the workbook to a file.
                // ------------------------------------------------------------
                string outputPath = "CustomOrientationAndFreeze.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Page orientation set to: {worksheet.PageSetup.Orientation}");
                Console.WriteLine("Top row frozen (header rows).");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}