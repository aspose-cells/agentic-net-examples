using System;
using Aspose.Cells;

namespace DeleteRangeExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Delete the range F1:F20 (zero‑based indices: rows 0‑19, column 5)
                // Shift the remaining cells upward to fill the gap
                worksheet.Cells.DeleteRange(
                    startRow: 0,          // Row 1
                    startColumn: 5,       // Column F
                    endRow: 19,           // Row 20
                    endColumn: 5,         // Column F
                    shiftType: ShiftType.Up);

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Range F1:F20 deleted and cells shifted up successfully.");
                Console.WriteLine($"Modified file saved as: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}