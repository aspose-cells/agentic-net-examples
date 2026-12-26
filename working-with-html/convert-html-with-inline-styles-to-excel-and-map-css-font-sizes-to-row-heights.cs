using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelConverter
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        /// 1. Path to the source HTML file (with inline styles).
        /// 2. Path where the resulting Excel file will be saved.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: HtmlToExcelConverter <input.html> <output.xlsx>");
                return;
            }

            string htmlPath = args[0];
            string excelPath = args[2 - 1]; // avoid magic number, just for clarity

            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                return;
            }

            try
            {
                // Load the HTML file into a workbook. Aspose.Cells parses inline CSS and applies it to cell styles.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(htmlPath, loadOptions);

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxColumn = cells.MaxDataColumn;

                    // For each row, determine the maximum font size among its cells.
                    for (int row = 0; row <= maxRow; row++)
                    {
                        double maxFontSizeInPoints = 0.0;

                        for (int col = 0; col <= maxColumn; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell == null) continue;

                            // The Font.Size property is already in points (Aspose converts CSS px to points).
                            double fontSize = cell.GetStyle().Font.Size;

                            // Some cells may have default size (0). Skip those.
                            if (fontSize > 0 && fontSize > maxFontSizeInPoints)
                            {
                                maxFontSizeInPoints = fontSize;
                            }
                        }

                        // If any font size was detected, adjust the row height.
                        if (maxFontSizeInPoints > 0)
                        {
                            // Row height is also expressed in points. Adding a small factor (e.g., 20%) for readability.
                            double desiredHeight = maxFontSizeInPoints * 1.2;
                            sheet.Cells.Rows[row].Height = desiredHeight;
                        }
                    }
                }

                // Save the workbook as an Excel file.
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully converted '{htmlPath}' to '{excelPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}