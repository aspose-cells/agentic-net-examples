using System;
using Aspose.Cells;

namespace DeleteColumnAndRecalculate
{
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
                // 2. Populate some sample data.
                //    A1 = 10, B1 = 20, C1 = 30
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["B1"].PutValue(20);
                sheet.Cells["C1"].PutValue(30);

                // -----------------------------------------------------------------
                // 3. Add a formula that sums the three cells.
                //    D1 = =A1+B1+C1
                // -----------------------------------------------------------------
                sheet.Cells["D1"].Formula = "=A1+B1+C1";

                // -----------------------------------------------------------------
                // 4. Save the workbook before modification (optional, for inspection).
                // -----------------------------------------------------------------
                string beforePath = "BeforeDeleteColumn.xlsx";
                workbook.Save(beforePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved before column deletion: {beforePath}");

                // -----------------------------------------------------------------
                // 5. Delete column B (zero‑based index 1). After deletion the
                //    original C column becomes the new B column.
                // -----------------------------------------------------------------
                sheet.Cells.DeleteColumn(1);
                Console.WriteLine("Column B deleted.");

                // -----------------------------------------------------------------
                // 6. Recalculate all formulas in the workbook.
                //    This updates D1 so that it now sums A1 (10) + B1 (which is
                //    the former C1, value 30) + C1 (which is now empty, value 0).
                // -----------------------------------------------------------------
                workbook.CalculateFormula();
                Console.WriteLine("All formulas recalculated.");

                // -----------------------------------------------------------------
                // 7. Retrieve and display the result of the formula in D1.
                // -----------------------------------------------------------------
                string result = sheet.Cells["D1"].StringValue;
                Console.WriteLine($"Result of formula in D1 after column deletion: {result}");

                // -----------------------------------------------------------------
                // 8. Save the final workbook.
                // -----------------------------------------------------------------
                string afterPath = "AfterDeleteColumn.xlsx";
                workbook.Save(afterPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved after column deletion: {afterPath}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}