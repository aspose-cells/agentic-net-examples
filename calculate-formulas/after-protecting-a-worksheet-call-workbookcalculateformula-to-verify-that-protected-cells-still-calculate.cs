using System;
using Aspose.Cells;

namespace ProtectedWorksheetFormulaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data
                sheet.Cells["A1"].PutValue(10);   // First operand
                sheet.Cells["B1"].PutValue(25);   // Second operand

                // 3. Set a formula that adds the two cells (result will be placed in C1)
                sheet.Cells["C1"].Formula = "=A1+B1";

                // 4. Protect the worksheet with a password
                // The overload requires the old password; for a new sheet it can be empty
                string password = "SecretPwd123";
                sheet.Protect(ProtectionType.All, password, string.Empty);

                // Verify protection status (optional, for debugging)
                Console.WriteLine($"Worksheet protected: {sheet.IsProtected}");

                // 5. Calculate all formulas in the workbook
                // Even though the sheet is protected, calculation should still occur
                workbook.CalculateFormula();

                // 6. Retrieve and display the calculated result
                object result = sheet.Cells["C1"].Value;
                Console.WriteLine($"Calculated value in C1 (A1+B1) after protection: {result}");

                // 7. Save the workbook to disk to visually confirm protection and formula
                string outputPath = "ProtectedWorksheetCalc.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are reported here
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}