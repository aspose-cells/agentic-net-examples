// Title: How to ungroup rows and restore original row heights using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# ungroup rows while keeping original heights | how to verify row height after calling UngroupRows in Aspose.Cells | check if rows remain hidden after ungrouping with Aspose.Cells .NET | C# example to group rows, hide them, then ungroup and validate visibility using Aspose.Cells | save workbook after ungrouping rows to confirm height restoration in Aspose.Cells
// Tags: Aspose.Cells UngroupRows API | row height preservation Aspose.Cells | row hidden status verification Aspose.Cells | group rows Excel Aspose.Cells | validate row height after ungroup Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRowUngroupDemo
{
    // The sample creates a workbook, assigns distinct heights to rows 3‑5, groups and hides them, then ungroups the rows, checks that each row's height matches the original values and that the rows are visible, and finally saves the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Define the rows we will work with and set distinct heights.
                // -----------------------------------------------------------------
                int startRow = 2; // zero‑based index (row 3 in Excel)
                int endRow = 4;   // row 5 in Excel
                double[] originalHeights = new double[endRow - startRow + 1];

                Console.WriteLine("Setting original row heights:");
                for (int i = startRow; i <= endRow; i++)
                {
                    double height = 15 + (i - startRow) * 5; // 15, 20, 25 points
                    sheet.Cells.SetRowHeight(i, height);
                    originalHeights[i - startRow] = height;
                    Console.WriteLine($"  Row {i + 1}: {height} points");
                }

                // -----------------------------------------------------------------
                // 3. Group the rows (hide them).
                // -----------------------------------------------------------------
                Console.WriteLine("\nGrouping rows...");
                sheet.Cells.GroupRows(startRow, endRow, true); // true = hide grouped rows

                // Verify that the rows are now hidden.
                Console.WriteLine("Hidden status after grouping:");
                for (int i = startRow; i <= endRow; i++)
                {
                    bool hidden = sheet.Cells.IsRowHidden(i);
                    Console.WriteLine($"  Row {i + 1}: IsHidden = {hidden}");
                }

                // -----------------------------------------------------------------
                // 4. Ungroup the same rows.
                // -----------------------------------------------------------------
                Console.WriteLine("\nUngrouping rows...");
                sheet.Cells.UngroupRows(startRow, endRow);

                // -----------------------------------------------------------------
                // 5. Verify that row heights are unchanged and rows are visible.
                // -----------------------------------------------------------------
                bool allHeightsMatch = true;
                Console.WriteLine("\nVerifying row heights after ungrouping:");
                for (int i = startRow; i <= endRow; i++)
                {
                    double currentHeight = sheet.Cells.GetRowHeight(i);
                    double expectedHeight = originalHeights[i - startRow];
                    bool hidden = sheet.Cells.IsRowHidden(i);

                    Console.WriteLine($"  Row {i + 1}: Height = {currentHeight} points, Expected = {expectedHeight} points, IsHidden = {hidden}");

                    if (Math.Abs(currentHeight - expectedHeight) > 0.001)
                    {
                        allHeightsMatch = false;
                        Console.WriteLine($"    *** MISMATCH detected for row {i + 1} ***");
                    }

                    if (hidden)
                    {
                        allHeightsMatch = false;
                        Console.WriteLine($"    *** ROW STILL HIDDEN after ungrouping for row {i + 1} ***");
                    }
                }

                // -----------------------------------------------------------------
                // 6. Report final result.
                // -----------------------------------------------------------------
                if (allHeightsMatch)
                {
                    Console.WriteLine("\nSUCCESS: All row heights reverted to original values and rows are visible.");
                }
                else
                {
                    Console.WriteLine("\nFAILURE: One or more rows did not revert correctly.");
                }

                // -----------------------------------------------------------------
                // 7. (Optional) Save the workbook to verify visually.
                // -----------------------------------------------------------------
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outputPath = Path.Combine(desktop, "RowUngroupDemo.xlsx");

                // Ensure the directory exists (Desktop should always exist, but guard anyway)
                string? outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
