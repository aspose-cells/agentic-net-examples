// Title: How to auto‑fit rows in a specific range while ignoring merged cells using AutoFitterOptions in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells AutoFitRows ignore merged cells for selected rows | Set AutoFitterOptions to exclude merged cells when auto‑fitting row height in .NET | Apply AutoFitRows with custom options to a row range in Aspose.Cells | Adjust row height without merged cell influence using Aspose.Cells C# | AutoFitRows with AutoFitMergedCellsType.None example in Aspose.Cells
// Tags: AutoFitRows with AutoFitterOptions C# | ignore merged cells row height Aspose.Cells | custom row range auto‑fit Aspose.Cells | AutoFitMergedCellsType.None usage | AutoFitWrappedTextType Paragraph example

using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitRowsIgnoreMergedCellsDemo
{
    // The sample creates a workbook, adds regular and merged cells, configures AutoFitterOptions (AutoFitMergedCellsType=None, AutoFitWrappedTextType=Paragraph, OnlyAuto=true, MaxRowHeight=200), and calls AutoFitRows for rows 0‑5 to adjust heights while ignoring the merged cell, then saves the file as AutoFitRows_IgnoreMergedCells.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some regular cells
                sheet.Cells["A1"].PutValue("Short text");
                sheet.Cells["A2"].PutValue("This is a longer piece of text that will cause the row to expand when auto‑fitted.");
                sheet.Cells["A3"].PutValue("Another line with\nline break to test wrapped text handling.");
                sheet.Cells["A4"].PutValue("Normal text");

                // Merge cells across rows 5 and 6 (zero‑based index 4 and 5) and add long text
                // Merge range: B5:C6 (rows 4‑5, columns 1‑2)
                sheet.Cells.Merge(4, 1, 2, 2);
                sheet.Cells["B5"].PutValue("This is a very long text placed inside a merged cell. " +
                                          "When AutoFitRows processes merged cells it can increase the row height " +
                                          "unnecessarily. We will ignore this merged cell in the auto‑fit operation.");

                // Define the row range to auto‑fit (rows 0 through 5 inclusive)
                int startRow = 0;
                int endRow = 5;

                // Configure AutoFitterOptions to ignore merged cells
                AutoFitterOptions options = new AutoFitterOptions
                {
                    // Setting to None tells the engine not to consider merged cells for height calculation
                    AutoFitMergedCellsType = AutoFitMergedCellsType.None,

                    // Optional: handle wrapped text as paragraph (each line considered)
                    AutoFitWrappedTextType = AutoFitWrappedTextType.Paragraph,

                    // Only auto‑fit rows that have not been manually sized
                    OnlyAuto = true,

                    // Do not limit the height (or set a reasonable max if desired)
                    MaxRowHeight = 200
                };

                // Apply AutoFitRows with the custom options
                sheet.AutoFitRows(startRow, endRow, options);

                // Save the workbook to the desktop (or current directory if desktop path unavailable)
                string desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outputPath = Path.Combine(string.IsNullOrEmpty(desktopPath) ? Directory.GetCurrentDirectory() : desktopPath,
                                                 "AutoFitRows_IgnoreMergedCells.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
