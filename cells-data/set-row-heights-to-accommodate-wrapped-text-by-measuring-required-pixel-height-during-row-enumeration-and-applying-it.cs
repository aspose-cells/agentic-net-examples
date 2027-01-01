using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the existing workbook
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Enable text wrapping for all cells
                Style wrapStyle = workbook.CreateStyle();
                wrapStyle.IsTextWrapped = true;
                StyleFlag wrapFlag = new StyleFlag { All = true };
                worksheet.Cells.ApplyStyle(wrapStyle, wrapFlag);

                // Auto‑fit rows and set exact height based on wrapped text
                int maxRow = worksheet.Cells.MaxDataRow;
                for (int rowIndex = 0; rowIndex <= maxRow; rowIndex++)
                {
                    // Auto‑fit the row to calculate required height
                    worksheet.AutoFitRow(rowIndex);

                    // Get the calculated height in pixels
                    double heightInPixels = worksheet.Cells.GetRowHeightPixel(rowIndex);

                    // Convert pixels to points (1 point = 1/72 inch, 1 pixel = 1/96 inch)
                    double heightInPoints = heightInPixels * 72.0 / 96.0; // equivalent to heightInPixels * 0.75

                    // Apply the calculated height to the row
                    worksheet.Cells.SetRowHeight(rowIndex, heightInPoints);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to {outputPath}");
            }
            catch (Exception ex)
            {
                // Handle any unexpected errors
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}