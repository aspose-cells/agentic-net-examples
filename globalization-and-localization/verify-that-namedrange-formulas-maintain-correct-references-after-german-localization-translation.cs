using System;
using System.IO;
using Aspose.Cells;

namespace NamedRangeLocalizationVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate some data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill A1:A3 with numbers 1, 2, 3
                cells["A1"].PutValue(1);
                cells["A2"].PutValue(2);
                cells["A3"].PutValue(3);

                // ------------------------------------------------------------
                // 2. Define a named range "MyRange" that refers to A1:A3.
                // ------------------------------------------------------------
                // Add returns the index of the newly created name.
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name myRange = workbook.Worksheets.Names[nameIndex];
                // RefersTo is a string in A1 style, must start with '='
                myRange.RefersTo = "=Sheet1!$A$1:$A$3";

                // ------------------------------------------------------------
                // 3. Use the named range in a formula (standard English locale).
                // ------------------------------------------------------------
                // Put the formula =SUM(MyRange) into B1
                cells["B1"].Formula = "=SUM(MyRange)";

                // Calculate the workbook
                workbook.CalculateFormula();

                // Retrieve the calculated value
                double resultEnglish = cells["B1"].DoubleValue;

                Console.WriteLine("=== Before German Localization ===");
                Console.WriteLine($"Formula in B1 : {cells["B1"].Formula}");
                Console.WriteLine($"Calculated value : {resultEnglish}");
                Console.WriteLine($"Named range \"MyRange\" refers to : {myRange.RefersTo}");
                Console.WriteLine();

                // ------------------------------------------------------------
                // 4. Apply German globalization settings.
                //    In German Excel the SUM function is called "SUMME".
                // ------------------------------------------------------------
                SettableGlobalizationSettings germanSettings = new SettableGlobalizationSettings();

                // Map the standard function name "SUM" to its German equivalent "SUMME".
                // The third parameter (bidirectional) = true allows reverse mapping as well.
                germanSettings.SetLocalFunctionName("SUM", "SUMME", true);

                // Assign the custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = germanSettings;

                // ------------------------------------------------------------
                // 5. Update the formula to use the German function name.
                //    The named range name stays the same ("MyRange").
                // ------------------------------------------------------------
                cells["B2"].Formula = "=SUMME(MyRange)";

                // Re‑calculate after changing the formula.
                workbook.CalculateFormula();

                double resultGerman = cells["B2"].DoubleValue;

                Console.WriteLine("=== After German Localization ===");
                Console.WriteLine($"Formula in B2 : {cells["B2"].Formula}");
                Console.WriteLine($"Calculated value : {resultGerman}");
                Console.WriteLine($"Named range \"MyRange\" still refers to : {myRange.RefersTo}");
                Console.WriteLine();

                // ------------------------------------------------------------
                // 6. Verify that both results are identical.
                // ------------------------------------------------------------
                if (Math.Abs(resultEnglish - resultGerman) < 1e-9)
                {
                    Console.WriteLine("SUCCESS: Named‑range reference remained correct after German localization.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Result mismatch after localization.");
                }

                // ------------------------------------------------------------
                // 7. Save the workbook for manual inspection (optional).
                // ------------------------------------------------------------
                string outPath = "NamedRangeLocalizationDemo.xlsx";

                // Ensure the directory exists before saving
                string outDir = Path.GetDirectoryName(outPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}