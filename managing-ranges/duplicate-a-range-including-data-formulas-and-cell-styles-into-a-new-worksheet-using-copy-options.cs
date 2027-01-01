// Title: Duplicate an Excel range with data, formulas, and styles to another worksheet using Aspose.Cells PasteOptions in C#
// Common Searches: Aspose.Cells C# copy a range with formulas and formatting to a different worksheet | How to use PasteOptions to duplicate a range preserving styles in Aspose.Cells | Copy Excel range including cell styles and formulas with Aspose.Cells .NET | Duplicate A1:C5 range to new sheet while keeping formulas using Aspose.Cells | C# example for copying range with PasteType.All in Aspose.Cells
// Tags: range copy using PasteOptions API | preserve cell formatting and formulas Aspose.Cells | duplicate worksheet range C# example | PasteType.All copy operation Aspose.Cells | copy range A1:C5 to new worksheet

using System;
using Aspose.Cells;
using System.Drawing;

// The code creates a workbook, fills cells A1:C5 with numeric values, adds a SUM formula in D1, applies a bold light‑blue style to the source range, then copies A1:C5 to a new worksheet using a PasteOptions object set to PasteType.All, recalculates formulas, and saves the file as RangeDuplicated.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet (source)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet srcSheet = workbook.Worksheets[0];
            srcSheet.Name = "Source";

            // -----------------------------------------------------------------
            // 2. Populate the source range with data, formulas and apply style
            // -----------------------------------------------------------------
            Cells srcCells = srcSheet.Cells;

            // Fill some numeric data
            for (int row = 0; row < 5; row++)
            {
                for (int col = 0; col < 3; col++)
                {
                    srcCells[row, col].PutValue(row * 10 + col);
                }
            }

            // Add a formula that sums the first row
            srcCells["D1"].Formula = "=SUM(A1:C1)";

            // Apply a distinct style to the source range (A1:C5)
            Style style = workbook.CreateStyle();
            style.Font.Name = "Calibri";
            style.Font.Size = 12;
            style.Font.IsBold = true;
            style.ForegroundColor = Color.LightBlue;
            style.Pattern = BackgroundType.Solid;

            Aspose.Cells.Range srcRange = srcCells.CreateRange("A1:C5");
            srcRange.ApplyStyle(style, new StyleFlag { All = true });

            // -----------------------------------------------------------------
            // 3. Add a new worksheet that will receive the duplicated range
            // -----------------------------------------------------------------
            int destIndex = workbook.Worksheets.Add();
            Worksheet destSheet = workbook.Worksheets[destIndex];
            destSheet.Name = "Destination";

            // -----------------------------------------------------------------
            // 4. Define source and destination ranges
            // -----------------------------------------------------------------
            Aspose.Cells.Range destinationRange = destSheet.Cells.CreateRange("A1:C5");

            // -----------------------------------------------------------------
            // 5. Set up PasteOptions to copy everything (data, formulas, styles)
            // -----------------------------------------------------------------
            PasteOptions pasteOptions = new PasteOptions
            {
                PasteType = PasteType.All, // copy everything
                SkipBlanks = false,
                Transpose = false
            };

            // -----------------------------------------------------------------
            // 6. Perform the copy using the destination range's Copy method
            // -----------------------------------------------------------------
            destinationRange.Copy(srcRange, pasteOptions);

            // -----------------------------------------------------------------
            // 7. Recalculate formulas so that the copied formula shows a result
            // -----------------------------------------------------------------
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 8. Save the workbook
            // -----------------------------------------------------------------
            string outFile = "RangeDuplicated.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Range duplicated successfully. File saved as '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while duplicating the range:");
            Console.WriteLine(ex.Message);
        }
    }
}
