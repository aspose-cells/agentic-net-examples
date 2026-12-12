// Title: Offset a cell range upward by five rows and copy its formatting back using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# offset a range by -5 rows and copy its style to the original range | C# example using GetOffset and CopyStyle methods in Aspose.Cells | How to move a range up and transfer formatting with Aspose.Cells .NET | Copy formatting from an offset range back to the source range using Aspose.Cells API | Offset a range upward without moving data in Aspose.Cells for .NET
// Tags: GetOffset method Aspose.Cells C# | CopyStyle between ranges Aspose.Cells | offset range rows Aspose.Cells .NET | apply formatting from offset range Aspose.Cells | range formatting transfer C# Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRangeOffsetAndCopyFormatting
{
    // The C# program creates a new workbook, defines a source range (A6:D10) with sample data and a bold dark‑blue style, obtains an offset range five rows upward (A1:D5) using the GetOffset method, applies a different light‑gray style to the offset range, copies the offset range's formatting back to the original range with CopyStyle, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output workbook path
                string outputPath = "OffsetCopyFormattingDemo.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 1. Prepare a source range with some sample data and formatting
                // -----------------------------------------------------------------
                // Define the original range (e.g., A6:D10)
                Aspose.Cells.Range sourceRange = worksheet.Cells.CreateRange("A6:D10");

                // Fill the range with sample values
                int rows = sourceRange.RowCount;
                int cols = sourceRange.ColumnCount;
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        sourceRange[r, c].PutValue($"R{r + 6}C{c + 1}");
                    }
                }

                // Create a style to apply to the source range
                Style sourceStyle = workbook.CreateStyle();
                sourceStyle.Font.IsBold = true;
                sourceStyle.Font.Color = Color.White;
                sourceStyle.Font.Size = 12;
                sourceStyle.ForegroundColor = Color.DarkBlue;
                sourceStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the source range (all style properties)
                StyleFlag flagAll = new StyleFlag { All = true };
                sourceRange.ApplyStyle(sourceStyle, flagAll);

                // -----------------------------------------------------------------
                // 2. Offset the range five rows upward
                // -----------------------------------------------------------------
                // Get a range that is shifted -5 rows (up) and 0 columns (no horizontal shift)
                Aspose.Cells.Range offsetRange = sourceRange.GetOffset(-5, 0);

                // Validate that the offset range is within worksheet bounds
                if (offsetRange.FirstRow < 0)
                {
                    Console.WriteLine("Offset range goes beyond the top of the worksheet. Adjusting to start at row 0.");
                    // Re‑create the offset range starting at row 0 with the same size
                    offsetRange = worksheet.Cells.CreateRange(0, sourceRange.FirstColumn, rows, cols);
                }

                // Give the offset range a different visual style for demonstration
                Style offsetStyle = workbook.CreateStyle();
                offsetStyle.Font.IsBold = false;
                offsetStyle.Font.Color = Color.Black;
                offsetStyle.Font.Size = 10;
                offsetStyle.ForegroundColor = Color.LightGray;
                offsetStyle.Pattern = BackgroundType.Solid;
                offsetRange.ApplyStyle(offsetStyle, flagAll);

                // -----------------------------------------------------------------
                // 3. Copy formatting from the offset range back to the original range
                // -----------------------------------------------------------------
                sourceRange.CopyStyle(offsetRange);

                // -----------------------------------------------------------------
                // 4. Save the workbook
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Original range (A6:D10) now has the formatting of the offset range (A1:D5).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
