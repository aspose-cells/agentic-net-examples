using System;
using Aspose.Cells;

namespace FormulaArgumentCommaFix
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate some sample numeric data.
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // 3. Set a formula that uses semicolons as argument separators.
                // This is typical for locales where the list separator is ';'.
                // In a US/UK environment (comma separator) the formula will be invalid.
                string originalFormula = "=SUM(A1;A2;A3)";
                cells["B1"].Formula = originalFormula;
                Console.WriteLine($"Original formula set in B1: {originalFormula}");

                // 4. Detect and replace semicolons with commas.
                // Aspose.Cells does not automatically convert the separator based on region,
                // so we manually adjust the formula string.
                string correctedFormula = originalFormula.Replace(';', ',');
                if (correctedFormula != originalFormula)
                {
                    cells["B1"].Formula = correctedFormula;
                    Console.WriteLine($"Formula corrected to use commas: {correctedFormula}");
                }

                // 5. Ensure the workbook uses a region that expects commas.
                // This step is optional but guarantees that calculation works as expected.
                workbook.Settings.Region = CountryCode.USA; // forces comma as list separator

                // 6. Calculate all formulas in the workbook.
                workbook.CalculateFormula();

                // 7. Output the calculated result.
                Console.WriteLine($"Calculated value in B1: {cells["B1"].StringValue}");

                // 8. Save the workbook to verify the result visually if needed.
                string outPath = "FormulaCommaFixed.xlsx";
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}