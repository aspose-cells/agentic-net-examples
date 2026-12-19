// Title: Convert an HTML file to Excel and format large or small numbers in scientific notation using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load HTML and export to XLSX with custom number format | apply scientific notation format to numeric cells after importing HTML in Aspose.Cells | auto‑fit rows after setting custom styles in an Aspose.Cells workbook | detect values that need scientific notation when converting HTML to Excel in .NET | iterate through workbook cells to conditionally format numbers with Aspose.Cells
// Tags: HTML to XLSX conversion using Aspose.Cells C# | apply custom scientific notation 0.00E+00 in Aspose.Cells | conditional numeric formatting by magnitude Aspose.Cells | auto-fit rows after style changes Aspose.Cells | iterate cells in workbook Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelScientificNotation
{
    // The example loads an HTML file into an Aspose.Cells Workbook, scans all used cells, and applies a custom number format "0.00E+00" to numeric values that are very large (≥ 1e5) or very small (≤ 1e‑4) so they appear in scientific notation. Each processed row is auto‑fitted before the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths (adjust as needed)
            string inputHtmlPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.html");
            string outputExcelPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            // Verify that the input HTML file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found at '{inputHtmlPath}'.");
                Console.WriteLine("Please place a valid HTML file named 'input.html' in the executable directory.");
                return;
            }

            try
            {
                // Load the HTML file into a Workbook
                Workbook workbook = new Workbook(inputHtmlPath);
                Console.WriteLine("HTML file loaded successfully.");

                // Iterate through all worksheets and cells
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Loop through all used cells only for performance
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only numeric cells
                            if (cell.Type == CellValueType.IsNumeric)
                            {
                                double value = cell.DoubleValue;
                                double absVal = Math.Abs(value);

                                // Determine if the value would normally be displayed in scientific notation
                                // (very large or very small numbers)
                                bool needsScientific = (absVal >= 1e5) || (absVal > 0 && absVal < 1e-4);

                                if (needsScientific)
                                {
                                    // Apply a custom number format for scientific notation
                                    Style style = cell.GetStyle();
                                    style.Custom = "0.00E+00"; // Example: 1.23E+04
                                    cell.SetStyle(style);
                                }
                            }
                        }

                        // Optional: autofit the row after processing to reflect new formatting
                        sheet.AutoFitRow(row);
                    }
                }

                // Save the workbook as an Excel file
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputExcelPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
