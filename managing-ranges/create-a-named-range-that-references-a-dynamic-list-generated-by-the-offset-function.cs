// Title: How to create a dynamic named range using OFFSET and COUNTA with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# define a named range that expands automatically with OFFSET and COUNTA | Generate a dynamic list range in an Excel .xlsx file using Aspose.Cells OFFSET formula | Sum values of a dynamic named range created by OFFSET in a C# Aspose.Cells workbook | Add a named range referencing a variable column A list in Aspose.Cells for .NET
// Tags: Aspose.Cells OFFSET dynamic named range | Aspose.Cells COUNTA range expansion | C# RefersTo property named range | Aspose.Cells SUM formula with named range | Excel .xlsx dynamic range C#

using System;
using Aspose.Cells;

namespace AsposeCellsDynamicNamedRange
{
    // The example creates a new workbook, fills column A with items and column B with quantities, defines a named range called "DynamicList" using an OFFSET formula combined with COUNTA to automatically cover all non‑empty cells in column A, applies the named range in a SUM formula, calculates the workbook, outputs the range reference and sum result, and saves the file as DynamicNamedRangeDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // 2. Populate some sample data in column A (the dynamic list source).
                //    We'll put a header in A1 and then a variable number of items starting at A2.
                sheet.Cells["A1"].PutValue("Item");
                string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                for (int i = 0; i < items.Length; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(items[i]); // A2, A3, ...
                }

                // 3. Add a numeric column B to demonstrate calculations on the dynamic list.
                sheet.Cells["B1"].PutValue("Quantity");
                int[] quantities = { 10, 20, 30, 40, 50 };
                for (int i = 0; i < quantities.Length; i++)
                {
                    sheet.Cells[i + 1, 1].PutValue(quantities[i]); // B2, B3, ...
                }

                // 4. Define a named range that uses the OFFSET function to create a dynamic range.
                //    The range will start at A2 and extend down as many rows as there are non‑empty cells
                //    in column A (excluding the header). The formula uses COUNTA to count the items.
                //    OFFSET(reference, rows, cols, height, width)
                //    =OFFSET(Sheet1!$A$2,0,0,COUNTA(Sheet1!$A$2:$A$100),1)
                string namedRangeFormula = "=OFFSET(Data!$A$2,0,0,COUNTA(Data!$A$2:$A$100),1)";

                int nameIndex = workbook.Worksheets.Names.Add("DynamicList");
                Name dynamicName = workbook.Worksheets.Names[nameIndex];
                dynamicName.RefersTo = namedRangeFormula;

                // 5. Use the dynamic named range in a formula – for example, sum the quantities
                //    that correspond to the items in the dynamic list.
                //    We'll place the formula in cell D2.
                sheet.Cells["D1"].PutValue("Sum of Quantities for Dynamic List");
                sheet.Cells["D2"].Formula = "=SUM(DynamicList)";

                // 6. Calculate all formulas so that the result is stored in the cell.
                workbook.CalculateFormula();

                // 7. Output the calculated result to the console.
                Console.WriteLine("Dynamic named range 'DynamicList' refers to: " + dynamicName.RefersTo);
                Console.WriteLine("Sum of quantities (cell D2) = " + sheet.Cells["D2"].Value);

                // 8. Save the workbook to verify the named range and formula visually.
                string outputPath = "DynamicNamedRangeDemo.xlsx";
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
