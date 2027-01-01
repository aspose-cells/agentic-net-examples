using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using System.Drawing;

namespace ConditionalFormattingPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel file and output PDF file
            string inputPath = "ConditionalFormattingDemo.xlsx";
            string outputPath = "ConditionalFormattingDemo.pdf";

            try
            {
                // Ensure the input file exists; if not, create a sample workbook with conditional formatting
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbookWithConditionalFormatting(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook (guard against missing file)
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep each worksheet on a separate page
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing conditional formatting rules.
        /// The workbook will have a range of values with a two‑color scale applied.
        /// </summary>
        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithConditionalFormatting(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate sample data (numeric values)
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        ws.Cells[row, col].PutValue(row * 5 + col + 1);
                    }
                }

                // Define the range A1:E10
                int startRow = 0, startColumn = 0, totalRows = 10, totalColumns = 5;
                string range = $"A1:{CellIndexToName(startRow + totalRows - 1, startColumn + totalColumns - 1)}";

                // Add a conditional formatting collection
                int cfIndex = ws.ConditionalFormattings.Add();
                var cf = ws.ConditionalFormattings[cfIndex];

                // Define the area for the conditional formatting
                CellArea area = new CellArea
                {
                    StartRow = startRow,
                    StartColumn = startColumn,
                    EndRow = startRow + totalRows - 1,
                    EndColumn = startColumn + totalColumns - 1
                };
                cf.AddArea(area);

                // Add a two‑color scale condition
                int conditionIndex = cf.AddCondition(FormatConditionType.ColorScale);
                FormatCondition condition = cf[conditionIndex];

                // Configure the two‑color scale (min and max)
                condition.ColorScale.MinColor = Color.LightGreen;
                condition.ColorScale.MaxColor = Color.LightCoral;

                // Save the workbook
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Converts zero‑based row and column indexes to an Excel cell name (e.g., 0,0 => "A1").
        /// </summary>
        private static string CellIndexToName(int row, int column)
        {
            // Convert column index to letters
            string columnName = "";
            int dividend = column + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Row numbers are 1‑based in Excel
            return $"{columnName}{row + 1}";
        }
    }
}