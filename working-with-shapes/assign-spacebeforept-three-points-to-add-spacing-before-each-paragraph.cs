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

            // Verify that the input workbook exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the existing Excel workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Example operation: set a uniform row height (15 points) for the sheet
                    sheet.Cells.StandardHeight = 15;

                    // Example operation: apply a style (font size 12) to all cells in the sheet
                    Style style = workbook.CreateStyle();
                    style.Font.Size = 12;

                    StyleFlag styleFlag = new StyleFlag
                    {
                        All = true
                    };

                    sheet.Cells.ApplyStyle(style, styleFlag);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook successfully saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Catch any runtime exceptions and display an error message
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}