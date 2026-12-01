// Title: How to automatically clear cached custom function results when dependent cells change using Aspose.Cells for .NET
// Common Searches: Aspose.Cells automatically clear custom function cache after cell update in C# | Recalculate formulas to refresh dependent cell values in an Aspose.Cells workbook | Force Aspose.Cells to recalculate without manual cache clearing in .NET | How to make custom functions re‑evaluate when source cells change using Aspose.Cells | C# code to trigger formula recalculation after editing worksheet data with Aspose.Cells
// Tags: Aspose.Cells automatic formula cache refresh | clear custom function cache Aspose.Cells .NET | recalculate workbook formulas Aspose.Cells C# | dependent cell update triggers formula recompute Aspose.Cells | invalidate cached calculations Aspose.Cells

using System;
using Aspose.Cells;

namespace InvalidateCustomFunctionCacheDemo
{
    // The example creates a workbook, fills cells A1‑B2, assigns a SUM formula to C1, calculates the workbook to cache the result, modifies a dependent cell, calls CalculateFormula again to automatically invalidate the cached custom function result, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate data and set a standard SUM formula.
                cells["A1"].PutValue(10);
                cells["B1"].PutValue(20);
                cells["A2"].PutValue(30);
                cells["B2"].PutValue(40);
                cells["C1"].Formula = "=SUM(A1,B1,A2,B2)";

                // Initial calculation – result will be cached internally.
                workbook.CalculateFormula();
                Console.WriteLine("Initial SUM result (cached): " + cells["C1"].StringValue);

                // Modify a dependent cell.
                cells["A1"].PutValue(100);

                // Re‑calculate formulas so the updated value is reflected.
                workbook.CalculateFormula();
                Console.WriteLine("After modification, SUM result (re‑calculated): " + cells["C1"].StringValue);

                // Save the workbook.
                string outputPath = "InvalidateCustomFunctionCacheDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
