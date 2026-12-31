using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace CopyRangeWithFormatting
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare paths
                string dataDir = Path.Combine(Directory.GetCurrentDirectory(), "Data");
                Directory.CreateDirectory(dataDir);
                string sourceFile = Path.Combine(dataDir, "Source.xlsx");
                string outputFile = Path.Combine(dataDir, "Result.xlsx");

                // If the source workbook does not exist, create one with sample data and styling
                if (!File.Exists(sourceFile))
                {
                    CreateSampleWorkbook(sourceFile);
                    Console.WriteLine($"Sample workbook created at: {sourceFile}");
                }

                // Load the workbook (ensure the file exists)
                Workbook workbook = new Workbook(sourceFile);

                // Source worksheet (first sheet)
                Worksheet srcSheet = workbook.Worksheets[0];

                // Destination worksheet (add a new sheet)
                Worksheet destSheet = workbook.Worksheets.Add("CopySheet");

                // Define the source range (B2:D5) that contains data and formatting
                Aspose.Cells.Range srcRange = srcSheet.Cells.CreateRange("B2:D5");

                // Define the destination range (A1:C4) on the new worksheet
                Aspose.Cells.Range destRange = destSheet.Cells.CreateRange("A1:C4");

                // Configure paste options to retain everything (values, formulas, formats, column widths, etc.)
                PasteOptions pasteOptions = new PasteOptions
                {
                    PasteType = PasteType.All,
                    SkipBlanks = false
                };

                // Perform the copy operation using the destination range's Copy method
                destRange.Copy(srcRange, pasteOptions);

                // Save the modified workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Range copied with formatting. Result saved at: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a sample workbook with data and various styles to demonstrate copying.
        /// </summary>
        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate data in B2:D5
                for (int row = 1; row <= 4; row++) // rows 2-5 (0‑based index)
                {
                    for (int col = 1; col <= 3; col++) // columns B-D (0‑based index)
                    {
                        ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Apply a style to the source range
                Style style = wb.CreateStyle();
                style.Font.Name = "Calibri";
                style.Font.Size = 12;
                style.Font.IsBold = true;
                style.ForegroundColor = Color.LightYellow;
                style.Pattern = BackgroundType.Solid;
                style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.BottomBorder].Color = Color.DarkBlue;
                style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.LeftBorder].Color = Color.DarkBlue;
                style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.RightBorder].Color = Color.DarkBlue;
                style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.TopBorder].Color = Color.DarkBlue;

                // Apply the style to the range B2:D5
                StyleFlag flag = new StyleFlag { All = true };
                Aspose.Cells.Range sourceRange = ws.Cells.CreateRange("B2:D5");
                sourceRange.ApplyStyle(style, flag);

                // Save the workbook
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
            }
        }
    }
}