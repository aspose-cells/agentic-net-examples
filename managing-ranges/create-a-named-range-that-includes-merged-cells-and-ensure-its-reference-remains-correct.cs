// Title: Define a workbook-level named range for merged cells and keep its reference after unmerging with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create named range that includes merged cells B2:D4 | How to keep named range address unchanged after unmerging cells in Aspose.Cells | C# Aspose.Cells define range for merged area and retrieve its reference | Preserve named range address when unmerging cells using Aspose.Cells .NET | Set value in merged cells via named range Aspose.Cells C#
// Tags: named range for merged cells Aspose.Cells | workbook level named range C# | merge cells then create range Aspose.Cells | unmerge cells retain named range address | set value in merged range Aspose.Cells

using System;
using Aspose.Cells;

namespace NamedRangeWithMergedCells
{
    // The example creates a new workbook, merges cells B2:D4 on the first worksheet, defines a workbook‑level Range covering the merged area, assigns it the name "MergedRange", writes a value, verifies the named range's address, then unmerges the cells while confirming the named range still points to the original address, and finally saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // Define the area that will be merged: B2:D4 (zero‑based indexes 1,1 to 3,3).
                int startRow = 1;      // B2 row index
                int startColumn = 1;   // B2 column index
                int totalRows = 3;     // rows 1,2,3 (B2 to D4)
                int totalColumns = 3;  // columns 1,2,3 (B2 to D4)

                // Merge the cells.
                sheet.Cells.Merge(startRow, startColumn, totalRows, totalColumns);

                // Create a Range object that covers the merged area.
                Aspose.Cells.Range mergedRange = sheet.Cells.CreateRange(startRow, startColumn, totalRows, totalColumns);

                // Assign a name to the range. This creates a workbook‑level named range.
                mergedRange.Name = "MergedRange";

                // Put a value into the merged range. The value will appear in the top‑left cell (B2).
                mergedRange.PutValue("Merged", true, true);

                // Verify that the named range refers to the correct address.
                Name named = workbook.Worksheets.Names["MergedRange"];
                Console.WriteLine("Named range 'MergedRange' refers to: " + named.RefersTo);

                // OPTIONAL: Demonstrate that the reference stays correct after unmerging.
                mergedRange.UnMerge(); // Unmerge the cells.
                Console.WriteLine("After UnMerge, named range still refers to: " + named.RefersTo);

                // Save the workbook.
                string outFile = "NamedRangeWithMergedCells.xlsx";
                workbook.Save(outFile);
                Console.WriteLine("Workbook saved to: " + outFile);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
