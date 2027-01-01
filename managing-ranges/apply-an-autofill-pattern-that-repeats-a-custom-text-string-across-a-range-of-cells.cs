// Title: How to repeat a custom text string across multiple cells using Aspose.Cells AutoFill in C#
// Common Searches: Aspose.Cells C# autofill same text down a column | Copy custom string to a range with AutoFillType.Copy in Aspose.Cells | Repeat value from A1 to A2:A10 using Aspose.Cells AutoFill | C# code to duplicate cell content across a range with Aspose.Cells | Using Aspose.Cells AutoFill to fill a column with identical text
// Tags: AutoFillType.Copy Aspose.Cells C# | repeat text across range Aspose.Cells | populate column with identical value C# | source and target range creation Aspose.Cells | save workbook after autofill Aspose.Cells

using System;
using Aspose.Cells;

namespace AutofillCustomTextDemo
{
    // The example creates a new workbook, writes "Sample Text" to cell A1, defines A1 as the source range and A2:A10 as the target range, then uses AutoFill with AutoFillType.Copy to repeat the text across the target range, prints each filled cell, and saves the workbook as AutofillCustomText.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define the custom text to repeat.
                string customText = "Sample Text";

                // Put the custom text into the source cell (A1).
                cells["A1"].PutValue(customText);

                // Create a source range that contains only the source cell.
                Aspose.Cells.Range sourceRange = cells.CreateRange("A1");

                // Define the target range where the text will be repeated (A2:A10).
                Aspose.Cells.Range targetRange = cells.CreateRange("A2:A10");

                // Use AutoFill with the Copy type to repeat the exact value.
                sourceRange.AutoFill(targetRange, AutoFillType.Copy);

                // Verify the result by printing the values in the target range.
                Console.WriteLine("Autofill result:");
                for (int row = 1; row <= 9; row++) // rows are zero‑based; A2 is row index 1
                {
                    Console.WriteLine($"Cell A{row + 1}: {cells[row, 0].StringValue}");
                }

                // Save the workbook to a file.
                string outputPath = "AutofillCustomText.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
