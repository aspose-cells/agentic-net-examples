using System;
using Aspose.Cells;

namespace AsposeCellsCalculationOptionsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -----------------------------------------------------------------
            // 2. Populate some data that will be used in formulas.
            // -----------------------------------------------------------------
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["B1"].PutValue(5);
            cells["B2"].PutValue(15);

            // -----------------------------------------------------------------
            // 3. Add a normal formula (will be calculated correctly).
            // -----------------------------------------------------------------
            cells["C1"].Formula = "=SUM(A1:A2)"; // Expected result: 30

            // -----------------------------------------------------------------
            // 4. Add a formula that will later become a #REF! error.
            //    The formula refers to column A. After we delete column A,
            //    the reference becomes invalid.
            // -----------------------------------------------------------------
            cells["D1"].Formula = "=SUM(A1:A2)"; // Will become #REF! after column deletion

            // -----------------------------------------------------------------
            // 5. Delete column A to force a #REF! error in the formula above.
            // -----------------------------------------------------------------
            sheet.Cells.DeleteColumn(0); // Deletes original column A

            // At this point:
            // - Cell C1 now contains the formula "=SUM(B1:B2)" (still valid).
            // - Cell D1 contains the formula "=SUM(#REF!)" (invalid reference).

            // -----------------------------------------------------------------
            // 6. Create CalculationOptions and set IgnoreError = true.
            //    This tells Aspose.Cells to ignore errors (like #REF!) during
            //    calculation instead of throwing an exception.
            // -----------------------------------------------------------------
            CalculationOptions calcOptions = new CalculationOptions
            {
                // When true, any error (e.g., #REF!, #DIV/0!) is treated as zero
                // and the calculation continues.
                IgnoreError = true
            };

            // -----------------------------------------------------------------
            // 7. Perform the calculation with the specified options.
            // -----------------------------------------------------------------
            try
            {
                workbook.CalculateFormula(calcOptions);
                Console.WriteLine("Workbook formulas calculated with IgnoreError = true.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected exception during calculation: " + ex.Message);
                return;
            }

            // -----------------------------------------------------------------
            // 8. Retrieve and display the results.
            // -----------------------------------------------------------------
            // C1 should contain the correct sum of the remaining values (5 + 15 = 20)
            // D1 had a #REF! reference; with IgnoreError it will be evaluated as 0.
            Console.WriteLine($"C1 (valid formula)   = {cells["C1"].Value}   (Formula: {cells["C1"].Formula})");
            Console.WriteLine($"D1 (invalid #REF!)   = {cells["D1"].Value}   (Formula: {cells["D1"].Formula})");

            // -----------------------------------------------------------------
            // 9. Save the workbook to verify the results in Excel (optional).
            // -----------------------------------------------------------------
            string outputPath = "CalculationOptions_IgnoreError_Output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}