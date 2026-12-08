// Title: Create a dynamic named range with OFFSET and COUNTA and use SUMIF for dependent calculations in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create dynamic named range using OFFSET and COUNTA | How to use SUMIF with a dynamic named range in Aspose.Cells .NET | Automatically expanding named range after adding rows in Aspose.Cells workbook | Recalculate formulas after inserting new data rows with Aspose.Cells | Retrieve address of a named range using GetRanges in Aspose.Cells
// Tags: dynamic named range OFFSET Aspose.Cells | SUMIF formula using named range Aspose.Cells | auto expanding range COUNTA Aspose.Cells | Workbook.CalculateFormula after data insertion | named range GetRanges method Aspose.Cells | save workbook as XLSX Aspose.Cells

using System;
using Aspose.Cells;

namespace DynamicNamedRangeDemo
{
    // The example creates a new workbook, fills columns A and B with item names and amounts, defines a dynamic named range "DynamicItems" using an OFFSET formula whose height is calculated with COUNTA, places a SUMIF formula in cell D2 that sums the Amount column for all items in the dynamic range, recalculates formulas, adds additional rows to demonstrate automatic range expansion, recalculates again to update the sum, and saves the workbook as DynamicNamedRangeDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data: Column A = Item names, Column B = Amounts
                string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                double[] amounts = { 10.5, 20.0, 15.75, 30.0, 25.25 };

                // Header row
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Amount");

                // Fill data rows starting at row 2 (index 1)
                for (int i = 0; i < items.Length; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(items[i]);   // Column A
                    sheet.Cells[i + 1, 1].PutValue(amounts[i]); // Column B
                }

                // ------------------------------------------------------------
                // Create a dynamic named range "DynamicItems" that expands as rows are added.
                // The formula uses OFFSET together with COUNTA to determine the current size.
                // OFFSET(start, rows, cols, height, width)
                //   start = Data!$A$2 (first data cell)
                //   height = COUNTA(Data!$A:$A)-1 (subtract header)
                // ------------------------------------------------------------
                int nameIndex = workbook.Worksheets.Names.Add("DynamicItems");
                Name dynamicName = workbook.Worksheets.Names[nameIndex];
                // RefersTo expects a string beginning with '='
                dynamicName.RefersTo = "=OFFSET(Data!$A$2,0,0,COUNTA(Data!$A:$A)-1,1)";

                // Verify the named range points to the correct area
                Aspose.Cells.Range[] ranges = dynamicName.GetRanges();
                Console.WriteLine("DynamicItems refers to: " + ranges[0].RefersTo);

                // ------------------------------------------------------------
                // Dependent calculation: Sum of Amounts for items listed in DynamicItems
                // We'll use SUMIF to sum Amount column where Item is in the dynamic list.
                // Formula placed in cell D2.
                // ------------------------------------------------------------
                sheet.Cells["D1"].PutValue("Sum of Dynamic Items");
                // SUMIF(range, criteria, sum_range)
                // criteria = "*" (any item)
                // sum_range = B2:B6 (Amount column)
                sheet.Cells["D2"].Formula = "=SUMIF(DynamicItems, \"*\", Data!$B$2:$B$6)";

                // Recalculate formulas
                workbook.CalculateFormula();

                // Output the result to console
                Console.WriteLine("Sum of amounts for dynamic item list: " + sheet.Cells["D2"].Value);

                // ------------------------------------------------------------
                // Demonstrate that the named range expands when we add more rows
                // Add two more items
                // ------------------------------------------------------------
                string[] newItems = { "Fig", "Grape" };
                double[] newAmounts = { 18.0, 22.5 };
                int startRow = items.Length + 1; // zero‑based index for next empty row

                for (int i = 0; i < newItems.Length; i++)
                {
                    sheet.Cells[startRow + i, 0].PutValue(newItems[i]);
                    sheet.Cells[startRow + i, 1].PutValue(newAmounts[i]);
                }

                // Re‑calculate after adding rows
                workbook.CalculateFormula();

                // The dynamic named range should now include the new rows automatically.
                // Re‑evaluate the sum.
                Console.WriteLine("After adding new rows, updated sum: " + sheet.Cells["D2"].Value);

                // Save the workbook to verify the named range and formulas
                string outputPath = "DynamicNamedRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
