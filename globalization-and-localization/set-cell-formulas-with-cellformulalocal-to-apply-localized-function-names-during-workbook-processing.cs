using System;
using Aspose.Cells;

namespace AsposeCellsFormulaLocalDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file (adjust as needed)
            const string outputPath = "FormulaLocalDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Define custom globalization settings to map the standard "SUM" function
                //    to a localized name (e.g., French "SOMME").
                SettableGlobalizationSettings globalizationSettings = new SettableGlobalizationSettings();
                // Parameters: standardName, localName, bidirectional (true allows reverse mapping)
                globalizationSettings.SetLocalFunctionName("SUM", "SOMME", true);

                // Apply the custom globalization settings to the workbook
                workbook.Settings.GlobalizationSettings = globalizationSettings;

                // 3. Populate the source range B1:B5 with sample numeric data
                for (int i = 0; i < 5; i++)
                {
                    cells[i, 1].PutValue(i + 1); // B1 = 1, B2 = 2, ..., B5 = 5
                }

                // 4. Set a formula using the localized function name via FormulaLocal.
                //    Note: FormulaLocal expects the formula string exactly as it would appear
                //    in the localized Excel UI (including the leading '=').
                cells["A1"].FormulaLocal = "=SOMME(B1:B5)";

                // 5. Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // 6. Retrieve and display the calculated result
                Console.WriteLine($"Result of localized formula in A1: {cells["A1"].Value}");

                // 7. Save the workbook to verify the formula is stored correctly
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}