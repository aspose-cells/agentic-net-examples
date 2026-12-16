// Title: Preserve cell formatting while copying a row with PasteOptions in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells copy a row and keep cell styles using PasteOptions | How to retain formatting when copying rows in an Excel workbook with Aspose.Cells .NET | Aspose.Cells PasteOptions PasteType.All example for row style preservation in C# | Copy Excel row with formatting preserved using Aspose.Cells API | Preserve font and background colors while copying rows with Aspose.Cells in .NET
// Tags: PasteOptions style preservation Aspose.Cells | Copy row with formatting C# | Aspose.Cells PasteType.All usage | Excel row copy retain cell style .NET | Range.Copy with PasteOptions example

using System;
using System.Drawing;
using Aspose.Cells;

namespace PreserveCellStylesOnRowCopy
{
    // The example creates a workbook, applies a bold red font on a yellow background to cells A1:C1, and then copies that row to A6:C6 using PasteOptions with PasteType.All, ensuring that both data and all cell formatting are preserved. It prints style details for verification and saves the file as PreserveStylesOnRowCopy.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output Excel file
                string outputPath = "PreserveStylesOnRowCopy.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // 1. Prepare source row (row 0) with data and a custom style
                // ------------------------------------------------------------
                // Populate some cells in the source row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["C1"].PutValue("Quantity");

                // Create a style: bold, red font, yellow background
                Style sourceStyle = workbook.CreateStyle();
                sourceStyle.Font.IsBold = true;
                sourceStyle.Font.Color = Color.Red;
                sourceStyle.ForegroundColor = Color.Yellow;
                sourceStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the whole source row (A1:C1)
                Aspose.Cells.Range sourceRange = cells.CreateRange("A1:C1");
                sourceRange.SetStyle(sourceStyle);

                // ------------------------------------------------------------
                // 2. Copy the source row (row index 0) to a destination row (row index 5)
                // ------------------------------------------------------------
                // Define the destination range (A6:C6)
                Aspose.Cells.Range destRange = cells.CreateRange("A6:C6");

                // Use PasteOptions to preserve all formatting and data
                PasteOptions pasteOptions = new PasteOptions
                {
                    PasteType = PasteType.All // copies values, formulas, formats, etc.
                };

                // Copy source range to destination range with the specified options
                sourceRange.Copy(destRange, pasteOptions);

                // ------------------------------------------------------------
                // 3. Verify that the style was copied (optional console output)
                // ------------------------------------------------------------
                Console.WriteLine("Source row style:");
                Console.WriteLine($"  Font Bold: {cells["A1"].GetStyle().Font.IsBold}");
                Console.WriteLine($"  Font Color: {cells["A1"].GetStyle().Font.Color}");
                Console.WriteLine($"  Background Color: {cells["A1"].GetStyle().ForegroundColor}");

                Console.WriteLine("Destination row style (row 6, cell A6):");
                Console.WriteLine($"  Font Bold: {cells["A6"].GetStyle().Font.IsBold}");
                Console.WriteLine($"  Font Color: {cells["A6"].GetStyle().Font.Color}");
                Console.WriteLine($"  Background Color: {cells["A6"].GetStyle().ForegroundColor}");

                // ------------------------------------------------------------
                // 4. Save the workbook to verify the result in Excel
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
