using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsCopyRange
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source and destination workbooks
            string sourcePath = "source.xlsx";
            string destinationPath = "copied_range.xlsx";

            // Ensure the source file exists; if not, create a sample workbook
            if (!File.Exists(sourcePath))
            {
                try
                {
                    CreateSampleSourceWorkbook(sourcePath);
                    Console.WriteLine($"Sample source workbook created at '{sourcePath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to create sample source workbook:");
                    Console.WriteLine(ex.Message);
                    return;
                }
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

                // Define the range to copy (adjust the address as needed)
                string rangeAddress = "A1:C5";
                Aspose.Cells.Range sourceRange = sourceSheet.Cells.CreateRange(rangeAddress);

                // Create a new workbook that will receive the copied range
                Workbook destinationWorkbook = new Workbook();
                Worksheet destinationSheet = destinationWorkbook.Worksheets[0];

                // Create a target range in the destination sheet with the same size
                Aspose.Cells.Range destinationRange = destinationSheet.Cells.CreateRange(rangeAddress);

                // Copy the entire range (data, formulas, formatting, etc.)
                sourceRange.Copy(destinationRange);
                Console.WriteLine($"Range '{rangeAddress}' copied from source to destination workbook.");

                // Set the workbook creation date metadata to the current timestamp
                destinationWorkbook.BuiltInDocumentProperties.CreatedTime = DateTime.Now;
                Console.WriteLine($"Destination workbook creation date set to {DateTime.Now}.");

                // Save the destination workbook
                destinationWorkbook.Save(destinationPath);
                Console.WriteLine($"Destination workbook saved as '{destinationPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a simple source workbook with sample data for demonstration purposes.
        /// </summary>
        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleSourceWorkbook(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate sample data in the range A1:C5
                for (int row = 0; row < 5; row++)
                {
                    for (int col = 0; col < 3; col++)
                    {
                        ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Apply a simple style to the range to demonstrate that formatting is also copied
                Style style = wb.CreateStyle();
                style.Font.IsBold = true;
                style.ForegroundColor = Color.LightYellow;
                style.Pattern = BackgroundType.Solid;

                StyleFlag flag = new StyleFlag { All = true };
                Aspose.Cells.Range range = ws.Cells.CreateRange("A1:C5");
                range.ApplyStyle(style, flag);

                wb.Save(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error creating sample workbook:");
                Console.WriteLine(ex.Message);
                throw;
            }
        }
    }
}