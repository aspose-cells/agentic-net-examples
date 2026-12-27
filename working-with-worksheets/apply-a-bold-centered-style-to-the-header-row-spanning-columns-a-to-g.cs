using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace ApplyHeaderStyle
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : string.Empty;
            string outputPath = "StyledHeader.xlsx";

            Workbook workbook = null;
            Worksheet worksheet = null;

            try
            {
                // Load existing workbook if the file exists; otherwise create a new one
                if (!string.IsNullOrWhiteSpace(inputPath) && File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    worksheet = workbook.Worksheets[0];
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    worksheet = workbook.Worksheets[0];
                    Console.WriteLine("Created a new workbook.");
                }

                // ------------------------------------------------------------
                // Create a style: bold font and centered horizontally
                // ------------------------------------------------------------
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.HorizontalAlignment = TextAlignmentType.Center;

                // Define which style attributes we want to apply
                StyleFlag flag = new StyleFlag
                {
                    FontBold = true,
                    HorizontalAlignment = true
                };

                // Apply the style to the header row (A1:G1)
                // Row index is 0 (first row), column index is 0 (A), 1 row high, 7 columns wide (A‑G)
                AsposeRange headerRange = worksheet.Cells.CreateRange(0, 0, 1, 7);
                headerRange.ApplyStyle(headerStyle, flag);

                // Optional: put sample header text if the cells are empty
                string[] headers = { "Header A", "Header B", "Header C", "Header D", "Header E", "Header F", "Header G" };
                for (int i = 0; i < headers.Length; i++)
                {
                    Cell cell = worksheet.Cells[0, i];
                    if (cell.Value == null)
                    {
                        cell.PutValue(headers[i]);
                    }
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with styled header to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}