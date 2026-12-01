// Title: Define a dynamic named range using OFFSET and COUNTA and apply it to a SUM formula with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create a named range that expands automatically with new rows | How to use OFFSET and COUNTA in a named range formula with Aspose.Cells | Apply a dynamic named range to a SUM calculation in a .NET workbook using Aspose.Cells | Recalculate formulas after adding data to a dynamic range in Aspose.Cells C# | Save a workbook that contains a formula‑based dynamic named range with Aspose.Cells
// Tags: dynamic named range OFFSET formula Aspose.Cells | COUNTA based range definition .NET | SUM calculation using named range Aspose.Cells | automatic range expansion workbook C# | formula recalculation after data addition Aspose.Cells

using System;
using Aspose.Cells;

namespace DynamicNamedRangeDemo
{
    // The example creates a new workbook, fills column A with items, defines a named range "DynamicList" using an OFFSET formula combined with COUNTA so the range grows as rows are added, uses this range in a SUM formula in cell B1, forces calculation, adds more items to demonstrate the dynamic behavior, recalculates, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved
            string outputPath = "DynamicNamedRangeDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate column A with some initial data
                // This column will serve as the dynamic list source
                sheet.Cells["A1"].PutValue("Item1");
                sheet.Cells["A2"].PutValue("Item2");
                sheet.Cells["A3"].PutValue("Item3");

                // Create a named range that expands automatically as items are added to column A
                // The formula uses OFFSET together with COUNTA to determine the height of the range
                // =OFFSET(Sheet1!$A$1,0,0,COUNTA(Sheet1!$A:$A),1)
                int nameIndex = workbook.Worksheets.Names.Add("DynamicList");
                Name dynamicName = workbook.Worksheets.Names[nameIndex];
                // Note: Use the sheet name in the formula to avoid ambiguity
                dynamicName.RefersTo = $"=OFFSET({sheet.Name}!$A$1,0,0,COUNTA({sheet.Name}!$A:$A),1)";

                // Use the dynamic named range in a dependent calculation (SUM)
                sheet.Cells["B1"].Formula = "=SUM(DynamicList)";
                // Force calculation so that the result is available immediately
                workbook.CalculateFormula();

                Console.WriteLine($"Initial sum of DynamicList (B1): {sheet.Cells["B1"].Value}");

                // Add more items to the source column to demonstrate the dynamic nature
                sheet.Cells["A4"].PutValue("Item4");
                sheet.Cells["A5"].PutValue("Item5");

                // Recalculate after adding new data
                workbook.CalculateFormula();

                Console.WriteLine($"After adding items, new sum of DynamicList (B1): {sheet.Cells["B1"].Value}");

                // Save the workbook to verify the named range and formulas are persisted
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the dynamic named range:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
