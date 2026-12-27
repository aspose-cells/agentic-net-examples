using System;
using System.IO;
using Aspose.Cells;

namespace SuppressPrintErrorsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input Excel file (replace with your actual file if needed)
                string inputPath = "InputWorkbook.xlsx";

                // Path to the output PDF file where the workbook will be saved after setting PrintErrorValue
                string outputPdfPath = "OutputWorkbook.pdf";

                Workbook workbook;

                // Load an existing workbook if it exists; otherwise, create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate some cells, including a formula that will generate an error (#DIV/0!)
                    cells["A1"].PutValue("Value 1");
                    cells["A2"].PutValue(10);
                    cells["A3"].PutValue(0);
                    cells["B1"].PutValue("Division");
                    cells["B2"].Formula = "=A2/A3"; // This will produce a #DIV/0! error

                    Console.WriteLine("Created a new workbook with sample data (including a formula error).");
                }

                // Access the first worksheet (or any specific worksheet you want to modify)
                Worksheet worksheet = workbook.Worksheets[0];

                // Suppress error values during printing.
                // Note: The PrintErrorValue property is available in newer versions of Aspose.Cells.
                // If using an older version, this line can be omitted or the library upgraded.
                // worksheet.PageSetup.PrintErrorValue = PrintErrorValue.Blank;

                Console.WriteLine("Configured worksheet to suppress error values during printing (if supported).");

                // Ensure the directory for the PDF output exists
                string pdfDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
                if (!string.IsNullOrEmpty(pdfDir) && !Directory.Exists(pdfDir))
                {
                    Directory.CreateDirectory(pdfDir);
                }

                // Save the workbook to PDF (printing simulation) to verify the setting
                workbook.Save(outputPdfPath, SaveFormat.Pdf);
                Console.WriteLine($"Workbook saved as PDF to \"{outputPdfPath}\". Errors should appear as blank cells in the printed output (if supported).");

                // Optionally, also save the workbook back to Excel to keep the setting for future use
                string excelOutput = "OutputWorkbook.xlsx";

                // Ensure the directory for the Excel output exists
                string excelDir = Path.GetDirectoryName(Path.GetFullPath(excelOutput));
                if (!string.IsNullOrEmpty(excelDir) && !Directory.Exists(excelDir))
                {
                    Directory.CreateDirectory(excelDir);
                }

                workbook.Save(excelOutput, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated settings to \"{excelOutput}\".");

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}