using System;
using System.IO;
using Aspose.Cells;

namespace TextToColumnsFixedWidthDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. Replace with your actual file path.
            const string inputPath = "input.xlsx";
            // Path where the result will be saved.
            const string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: '{inputPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                // Get the first worksheet (or change the index/name as needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // Column C is zero‑based index 2.
                int columnIndex = 2;

                // Find the last row that contains data in the worksheet.
                int lastRow = worksheet.Cells.MaxDataRow;
                if (lastRow < 0)
                {
                    Console.WriteLine("The worksheet does not contain any data.");
                    return;
                }

                // Define fixed‑width field sizes (example: three equal parts of length 10).
                int[] fieldWidths = new int[] { 10, 10, 10 };
                int fieldCount = fieldWidths.Length;

                // Process each row in the source column.
                for (int row = 0; row <= lastRow; row++)
                {
                    Cell srcCell = worksheet.Cells[row, columnIndex];
                    if (srcCell == null || srcCell.Value == null)
                        continue;

                    string text = srcCell.StringValue ?? string.Empty;
                    int startPos = 0;

                    // Split the text according to the defined widths.
                    for (int i = 0; i < fieldCount; i++)
                    {
                        int width = fieldWidths[i];
                        string part = string.Empty;

                        if (startPos < text.Length)
                        {
                            int length = Math.Min(width, text.Length - startPos);
                            part = text.Substring(startPos, length);
                        }

                        // Write the part to the destination column.
                        worksheet.Cells[row, columnIndex + i].PutValue(part);
                        startPos += width;
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"TextToColumns operation completed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}