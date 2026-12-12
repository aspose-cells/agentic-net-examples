// Title: Unmerge a vertically merged range B1:B4 and restore thin black borders for each cell using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells unmerge a vertical range and set thin black borders for each cell | Aspose.Cells .NET remove merged cells B1:B4 and add individual borders | How to restore cell borders after unmerging cells with Aspose.Cells in C# | Programmatically unmerge B1:B4 and apply thin borders using Aspose.Cells | Aspose.Cells example for unmerging cells and setting border style per cell
// Tags: unmerge range Aspose.Cells C# | apply thin borders Aspose.Cells | vertical merged cells handling Aspose.Cells | save workbook as Xlsx Aspose.Cells | create sample merged cells Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace UnmergeAndRestoreBorders
{
    // The example loads an existing workbook (or creates one) with cells B1:B4 merged, removes the merge, iterates through each cell in the former range to apply thin black borders on all sides, and saves the result as an Xlsx file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source workbook that contains the merged cells B1:B4.
                // If the file does not exist, create a sample workbook with the merged range.
                string sourcePath = "MergedCells.xlsx";
                Workbook workbook;

                if (File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    // Create a sample workbook and merge B1:B4 for demonstration purposes.
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Merge cells B1:B4 (vertical merge)
                    Aspose.Cells.Range mergedRange = ws.Cells.CreateRange("B1", "B4");
                    mergedRange.Merge();

                    // Apply a thick border to the merged area so we can see the change later.
                    Style mergedStyle = ws.Cells["B1"].GetStyle();
                    mergedStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thick;
                    mergedStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thick;
                    mergedStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thick;
                    mergedStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thick;
                    ws.Cells["B1"].SetStyle(mergedStyle);

                    // Save the sample file (optional, just for reference)
                    workbook.Save(sourcePath);
                }

                // Access the first worksheet (or change index/name as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range B1:B4 and unmerge it
                Aspose.Cells.Range rangeToUnmerge = worksheet.Cells.CreateRange("B1", "B4");
                rangeToUnmerge.UnMerge();

                // Restore individual borders for each cell in the former merged area
                int columnIndex = 1; // B column (zero‑based)
                for (int rowIndex = 0; rowIndex <= 3; rowIndex++) // Rows 0‑3 correspond to B1‑B4
                {
                    Cell cell = worksheet.Cells[rowIndex, columnIndex];
                    Style style = cell.GetStyle();

                    // Set thin borders on all four sides
                    style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                    style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                    style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                    style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                    // Set border color to black
                    style.Borders[BorderType.TopBorder].Color = Color.Black;
                    style.Borders[BorderType.BottomBorder].Color = Color.Black;
                    style.Borders[BorderType.LeftBorder].Color = Color.Black;
                    style.Borders[BorderType.RightBorder].Color = Color.Black;

                    cell.SetStyle(style);
                }

                // Save the result workbook
                string resultPath = "UnmergedResult.xlsx";
                workbook.Save(resultPath, SaveFormat.Xlsx);

                Console.WriteLine($"Unmerge completed. Result saved to '{resultPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
