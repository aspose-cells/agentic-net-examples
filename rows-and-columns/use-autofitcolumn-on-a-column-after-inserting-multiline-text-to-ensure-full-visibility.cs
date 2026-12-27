using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitColumnMultilineDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file path (in the current directory)
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "AutoFitColumnMultiline.xlsx");

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Choose the column to work with (e.g., column B -> index 1)
                int targetColumnIndex = 1; // B

                // Insert multiline text into a cell in the target column
                // Using Environment.NewLine for platform‑independent line breaks
                Cell cell = worksheet.Cells[0, targetColumnIndex]; // Row 0 (A1 style), column B
                cell.PutValue($"First line{Environment.NewLine}Second line{Environment.NewLine}Third line");

                // Enable text wrapping so the multiline content is displayed correctly
                Style style = cell.GetStyle();
                style.IsTextWrapped = true;
                cell.SetStyle(style);

                // Optionally, set a larger row height to see the effect before autofit
                // (AutoFitRows can be called later if needed)
                worksheet.AutoFitRow(0); // Ensure the row height fits the wrapped text

                // Display column width before autofit
                double widthBefore = worksheet.Cells.GetColumnWidth(targetColumnIndex);
                Console.WriteLine($"Column width before AutoFitColumn: {widthBefore}");

                // AutoFit the column to make the full multiline text visible
                worksheet.AutoFitColumn(targetColumnIndex);

                // Display column width after autofit
                double widthAfter = worksheet.Cells.GetColumnWidth(targetColumnIndex);
                Console.WriteLine($"Column width after AutoFitColumn: {widthAfter}");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}