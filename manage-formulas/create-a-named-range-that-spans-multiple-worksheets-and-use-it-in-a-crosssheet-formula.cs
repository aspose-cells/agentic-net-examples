using System;
using Aspose.Cells;

namespace MultiSheetNamedRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default has one worksheet)
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare worksheets and data
                // -------------------------------------------------
                // Rename the default sheet to "Sheet1"
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                // Add a second worksheet named "Sheet2"
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";

                // Populate some numeric data in both sheets (A1:A3)
                sheet1.Cells["A1"].PutValue(10);
                sheet1.Cells["A2"].PutValue(20);
                sheet1.Cells["A3"].PutValue(30);

                sheet2.Cells["A1"].PutValue(5);
                sheet2.Cells["A2"].PutValue(15);
                sheet2.Cells["A3"].PutValue(25);

                // -------------------------------------------------
                // 2. Create a named range that spans both worksheets
                // -------------------------------------------------
                // Add a new name to the workbook's name collection
                int nameIndex = workbook.Worksheets.Names.Add("MultiSheetRange");
                Name multiSheetName = workbook.Worksheets.Names[nameIndex];

                // The RefersTo string can contain a union of ranges separated by commas.
                // Note the leading '=' required by the API.
                multiSheetName.RefersTo = "=Sheet1!$A$1:$A$3,Sheet2!$A$1:$A$3";

                // Verify the named range was created correctly
                Console.WriteLine("Named range \"MultiSheetRange\" refers to: " + multiSheetName.RefersTo);

                // -------------------------------------------------
                // 3. Use the named range in a cross‑sheet formula
                // -------------------------------------------------
                // We'll place the formula in Sheet1 cell B1
                sheet1.Cells["B1"].Formula = "=SUM(MultiSheetRange)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the calculated result
                Console.WriteLine("Result of =SUM(MultiSheetRange) in Sheet1!B1: " + sheet1.Cells["B1"].Value);

                // -------------------------------------------------
                // 4. (Optional) Show each individual area of the named range
                // -------------------------------------------------
                try
                {
                    // Fully qualify Aspose.Cells.Range to avoid conflict with System.Range
                    Aspose.Cells.Range[] areas = multiSheetName.GetRanges();
                    for (int i = 0; i < areas.Length; i++)
                    {
                        Console.WriteLine($"Area {i + 1} belongs to worksheet \"{areas[i].Worksheet.Name}\" and refers to: {areas[i].RefersTo}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error retrieving named range areas: " + ex.Message);
                }

                // -------------------------------------------------
                // 5. Save the workbook to verify the result in Excel
                // -------------------------------------------------
                string outputPath = "MultiSheetNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}