// Title: How to lock Excel cells that use the Hyperlink theme color with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# lock cells with Hyperlink theme color | protect worksheet after locking cells based on font theme in .NET | unlock all cells then lock only hyperlink-colored cells using Aspose.Cells | detect ThemeColorType.Hyperlink and set IsLocked in C# | apply worksheet protection after style‑based cell locking Aspose.Cells
// Tags: hyperlink theme color cell lock Aspose.Cells | worksheet protection after style-based locking | unlock entire range then apply selective lock | detect ThemeColorType.Hyperlink in C# | programmatic IsLocked setting Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using AsposeRange = Aspose.Cells.Range;

namespace HyperlinkThemeLock
{
    // The example loads an Excel workbook, unlocks every cell, iterates through the used range to find cells whose font uses the Hyperlink theme color, marks those cells as locked, protects the worksheet, and saves the result as a new file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output_locked.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 1. Unlock all cells first – by default every cell is locked.
                // -----------------------------------------------------------------
                Style unlockedStyle = workbook.CreateStyle();
                unlockedStyle.IsLocked = false;

                // Apply the unlocked style to the whole used range
                AsposeRange usedRange = sheet.Cells.MaxDisplayRange;
                usedRange.ApplyStyle(unlockedStyle, new StyleFlag { All = true });

                // -----------------------------------------------------------------
                // 2. Scan all cells and lock those that use the Hyperlink theme color.
                // -----------------------------------------------------------------
                int maxRow = sheet.Cells.MaxDataRow;
                int maxCol = sheet.Cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        if (cell == null) continue;

                        Style cellStyle = cell.GetStyle();

                        // Check if the font uses the Hyperlink theme color
                        if (cellStyle.Font != null &&
                            cellStyle.Font.ThemeColor.ColorType == ThemeColorType.Hyperlink)
                        {
                            cellStyle.IsLocked = true;
                            cell.SetStyle(cellStyle);
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 3. Protect the worksheet so that locked cells cannot be edited.
                // -----------------------------------------------------------------
                sheet.Protect(ProtectionType.All);

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing completed. Locked cells saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
