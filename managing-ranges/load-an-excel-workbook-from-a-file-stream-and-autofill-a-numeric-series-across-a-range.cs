// Title: Load an Excel workbook from a FileStream and autofill a numeric series in C# using Aspose.Cells
// Common Searches: C# Aspose.Cells load workbook from FileStream and auto fill series | How to use Range.AutoFill with AutoFillType.Series after reading Excel via stream | Aspose.Cells example to generate numbers 1‑10 in a column from a file stream | Create a placeholder .xlsx when input file is missing and then apply AutoFill in Aspose.Cells | Using Aspose.Cells to define source and target ranges and autofill numeric series
// Tags: FileStream workbook loading Aspose.Cells C# | AutoFill numeric series Aspose.Cells | Range.AutoFill AutoFillType.Series | Placeholder workbook creation Aspose.Cells | Excel range definition Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsAutoFillDemo
{
    // The sample opens an existing Excel file (or creates a minimal placeholder if missing) using a FileStream, writes the values 1 and 2 to cells A1 and A2, defines source and target ranges, and calls Range.AutoFill with AutoFillType.Series to fill cells A3‑A10. It prints the filled values to the console and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists. If it does not, create a minimal workbook.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a placeholder workbook.");
                    CreatePlaceholderWorkbook(inputPath);
                }

                // Load the workbook from a file stream
                using (FileStream fs = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
                {
                    Workbook workbook = new Workbook(fs);

                    // Access the first worksheet and its cells collection
                    Worksheet worksheet = workbook.Worksheets[0];
                    Cells cells = worksheet.Cells;

                    // Set up the source numeric series (e.g., 1, 2)
                    cells["A1"].PutValue(1);
                    cells["A2"].PutValue(2);

                    // Define source and target ranges
                    AsposeRange sourceRange = cells.CreateRange("A1:A2");
                    AsposeRange targetRange = cells.CreateRange("A3:A10");

                    // Perform autofill using the Series type
                    sourceRange.AutoFill(targetRange, AutoFillType.Series);

                    // Optional: Verify the result by printing the filled values
                    Console.WriteLine("Autofilled values in column A (rows 1-10):");
                    for (int row = 0; row < 10; row++)
                    {
                        Console.WriteLine($"A{row + 1}: {cells[row, 0].IntValue}");
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">The file path where the workbook will be saved.</param>
        private static void CreatePlaceholderWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "Sheet1";
                // No initial data needed; the main program will populate the source cells.
                wb.Save(path);
                Console.WriteLine($"Placeholder workbook created at \"{path}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create placeholder workbook: {ex.Message}");
            }
        }
    }
}
