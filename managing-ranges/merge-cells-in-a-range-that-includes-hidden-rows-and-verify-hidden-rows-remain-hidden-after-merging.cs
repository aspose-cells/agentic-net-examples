// Title: Merging a cell range that includes hidden rows while preserving hidden state using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells merge range that contains hidden rows without unhiding them | preserve hidden row visibility after merging cells with Aspose.Cells .NET | Aspose.Cells create range A2:C4 and merge while keeping row 3 hidden | how to check hidden row status after merging cells in Aspose.Cells C# | merge cells across hidden rows using Aspose.Cells and verify hidden state
// Tags: Aspose.Cells merge cells when rows are hidden | maintain hidden row status after range merge Aspose.Cells | create Excel range and merge using Aspose.Cells C# | verify row IsHidden property post‑merge Aspose.Cells | save workbook with merged cells and hidden rows Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsMergeHiddenRowsDemo
{
    // The example creates a workbook, fills cells A2:C4, hides row 3, merges the range A2:C4, confirms the hidden row stays hidden after the merge, and saves the file as MergedHiddenRows.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data in the range A2:C4
                worksheet.Cells["A2"].PutValue("R2C1");
                worksheet.Cells["B2"].PutValue("R2C2");
                worksheet.Cells["C2"].PutValue("R2C3");

                worksheet.Cells["A3"].PutValue("R3C1");
                worksheet.Cells["B3"].PutValue("R3C2");
                worksheet.Cells["C3"].PutValue("R3C3");

                worksheet.Cells["A4"].PutValue("R4C1");
                worksheet.Cells["B4"].PutValue("R4C2");
                worksheet.Cells["C4"].PutValue("R4C3");

                // Hide the third row (zero‑based index 2, which corresponds to Excel row 3)
                int hiddenRowIndex = 2;
                worksheet.Cells.Rows[hiddenRowIndex].IsHidden = true;

                // Verify that the row is hidden before merging
                Console.WriteLine($"Before merge - Row {hiddenRowIndex + 1} hidden? {worksheet.Cells.Rows[hiddenRowIndex].IsHidden}");

                // Create a range that includes the hidden row (A2:C4) and merge it
                // Use fully qualified name to avoid ambiguity with System.Range
                Aspose.Cells.Range mergeRange = worksheet.Cells.CreateRange("A2", "C4");
                mergeRange.Merge();

                // After merging, check that the hidden row is still hidden
                bool isStillHidden = worksheet.Cells.Rows[hiddenRowIndex].IsHidden;
                Console.WriteLine($"After merge - Row {hiddenRowIndex + 1} hidden? {isStillHidden}");

                // Save the workbook
                string outputPath = "MergedHiddenRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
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
