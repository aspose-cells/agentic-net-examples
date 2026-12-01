// Title: How to copy a range with full formatting to a new worksheet using Aspose.Cells PasteOptions in C#
// Common Searches: aspnet copy range A1:C5 to another sheet preserving styles with Aspose.Cells | c# Aspose.Cells PasteOptions PasteType.All example for copying cells | how to retain cell formatting when copying a range between worksheets using Aspose.Cells | copy range with formatting to new worksheet Aspose.Cells .NET tutorial | Aspose.Cells copy cells between worksheets while keeping styles
// Tags: Aspose.Cells copy range with PasteOptions | retain cell styles Aspose.Cells | copy range between worksheets C# | PasteType.All usage Aspose.Cells | Excel range copy preserving formatting .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCopyRange
{
    // The sample loads a source workbook, defines the A1:C5 range on the first sheet, adds a new worksheet, and copies the range to the same address on the new sheet using PasteOptions with PasteType.All to preserve all data and styles, then saves the result as an XLSX file while handling missing files and exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            string sourceFile = "source.xlsx";
            string outputFile = "output.xlsx";

            // Verify that the source file exists before attempting to load it.
            if (!File.Exists(sourceFile))
            {
                Console.WriteLine($"Source file '{sourceFile}' not found.");
                return;
            }

            try
            {
                // Load the workbook that contains the source data.
                Workbook workbook = new Workbook(sourceFile);

                // Get the first worksheet (source worksheet).
                Worksheet srcSheet = workbook.Worksheets[0];

                // Define the source range that you want to copy (e.g., A1:C5).
                Aspose.Cells.Range srcRange = srcSheet.Cells.CreateRange("A1:C5");

                // Add a new worksheet that will receive the copied data.
                Worksheet destSheet = workbook.Worksheets.Add("CopySheet");

                // Define the destination range on the new worksheet.
                Aspose.Cells.Range destRange = destSheet.Cells.CreateRange("A1:C5");

                // Configure paste options to retain everything, including styles.
                PasteOptions pasteOptions = new PasteOptions
                {
                    PasteType = PasteType.All
                };

                // Perform the copy operation using the destination range's Copy method.
                destRange.Copy(srcRange, pasteOptions);

                // Save the workbook with the copied data.
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Range copied successfully from '{sourceFile}' to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred while copying the range:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
