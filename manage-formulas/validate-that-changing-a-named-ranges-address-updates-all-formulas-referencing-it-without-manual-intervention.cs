using System;
using System.IO;
using Aspose.Cells;

namespace NamedRangeUpdateDemo
{
    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // -----------------------------------------------------------------
                // 2. Populate initial data in cells A1 and A2.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);

                // -----------------------------------------------------------------
                // 3. Define a global named range "MyRange" that refers to A1:A2.
                // -----------------------------------------------------------------
                // Add the name to the global Names collection and set its reference.
                NameCollection globalNames = workbook.Worksheets.Names;
                int nameIndex = globalNames.Add("MyRange");
                Name myRange = globalNames[nameIndex];
                myRange.RefersTo = "='Sheet1'!$A$1:$A$2";

                // -----------------------------------------------------------------
                // 4. Insert a formula that uses the named range.
                //    Cell B1 will contain =SUM(MyRange)
                // -----------------------------------------------------------------
                sheet.Cells["B1"].Formula = "=SUM(MyRange)";

                // -----------------------------------------------------------------
                // 5. Calculate all formulas and display the result.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();
                Console.WriteLine("Initial SUM(MyRange) = " + sheet.Cells["B1"].Value);

                // -----------------------------------------------------------------
                // 6. Move the data to a new location (B1:B2) and update the named
                //    range to point to the new address.
                // -----------------------------------------------------------------
                sheet.Cells["B1"].PutValue(5);
                sheet.Cells["B2"].PutValue(15);

                // Update the RefersTo property of the existing named range.
                myRange.RefersTo = "='Sheet1'!$B$1:$B$2";

                // -----------------------------------------------------------------
                // 7. Re‑calculate formulas. The formula in B1 should now reflect the
                //    new range without any manual change to the formula itself.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();
                Console.WriteLine("After changing named range address, SUM(MyRange) = " + sheet.Cells["B1"].Value);

                // -----------------------------------------------------------------
                // 8. Save the workbook for visual verification (optional).
                // -----------------------------------------------------------------
                string outputPath = "NamedRangeUpdateDemo.xlsx";

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be printed to the console.
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}