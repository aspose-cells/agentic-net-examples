// Title: Validate French and English boolean localization for Excel formulas using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# display French boolean values in Excel cells | verify localized TRUE FALSE strings in a workbook with CultureInfo | calculate formulas and get localized StringValue from a cell using Aspose.Cells | set workbook culture to fr-FR and read boolean result as VRAI with Aspose.Cells | compare English and French boolean localization in Aspose.Cells C# example
// Tags: set workbook cultureinfo Aspose.Cells | calculate formulas Aspose.Cells C# | retrieve localized stringvalue Aspose.Cells | boolean localization Excel fr-FR Aspose.Cells | compare english french boolean display Aspose.Cells

using System;
using System.Globalization;
using Aspose.Cells;

namespace BooleanLocalizationValidation
{
    // The example creates two workbooks, assigns French (fr-FR) and English (en-US) CultureInfo to each, inserts TRUE() and FALSE() formulas, calculates them, and reads the cells' StringValue to confirm that French booleans appear as "VRAI"/"FAUX" (with a custom IF returning "Oui") while English booleans appear as "TRUE"/"FALSE". It outputs pass/fail results and saves the French workbook for manual inspection.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to a temporary workbook file (will be saved for inspection)
                const string outputPath = "BooleanLocalizationDemo.xlsx";

                // -----------------------------------------------------------------
                // 1. Create a new workbook and set the culture to French (France)
                // -----------------------------------------------------------------
                Workbook wb = new Workbook();
                // The CultureInfo influences how boolean values are displayed.
                wb.Settings.CultureInfo = new CultureInfo("fr-FR");

                Worksheet ws = wb.Worksheets[0];

                // ---------------------------------------------------------------
                // 2. Insert logical formulas that evaluate to TRUE and FALSE
                // ---------------------------------------------------------------
                // Cell A1 : =TRUE()
                ws.Cells["A1"].Formula = "=TRUE()";

                // Cell A2 : =FALSE()
                ws.Cells["A2"].Formula = "=FALSE()";

                // Cell A3 : =IF(A1, "Oui", "Non") – just to show that the
                //           formula engine works with the same culture.
                ws.Cells["A3"].Formula = "=IF(A1, \"Oui\", \"Non\")";

                // ---------------------------------------------------------------
                // 3. Calculate all formulas so that the values are materialized.
                // ---------------------------------------------------------------
                // Some Aspose.Cells versions require a CalculationOptions instance.
                wb.CalculateFormula(new CalculationOptions());

                // ---------------------------------------------------------------
                // 4. Retrieve the displayed (localized) string values.
                // ---------------------------------------------------------------
                string a1Display = ws.Cells["A1"].StringValue; // Expected: "VRAI"
                string a2Display = ws.Cells["A2"].StringValue; // Expected: "FAUX"
                string a3Display = ws.Cells["A3"].StringValue; // Expected: "Oui"

                // ---------------------------------------------------------------
                // 5. Validate the localization.
                // ---------------------------------------------------------------
                bool a1Ok = string.Equals(a1Display, "VRAI", StringComparison.OrdinalIgnoreCase);
                bool a2Ok = string.Equals(a2Display, "FAUX", StringComparison.OrdinalIgnoreCase);
                bool a3Ok = string.Equals(a3Display, "Oui", StringComparison.OrdinalIgnoreCase);

                Console.WriteLine("=== Boolean Localization Validation (fr-FR) ===");
                Console.WriteLine($"A1 formula result (expected 'VRAI'):  '{a1Display}'  -> {(a1Ok ? "PASS" : "FAIL")}");
                Console.WriteLine($"A2 formula result (expected 'FAUX'):  '{a2Display}'  -> {(a2Ok ? "PASS" : "FAIL")}");
                Console.WriteLine($"A3 formula result (expected 'Oui'):   '{a3Display}'  -> {(a3Ok ? "PASS" : "FAIL")}");

                // ---------------------------------------------------------------
                // 6. Repeat the test with the default (en-US) culture for comparison.
                // ---------------------------------------------------------------
                Workbook wbEn = new Workbook();
                wbEn.Settings.CultureInfo = new CultureInfo("en-US");
                Worksheet wsEn = wbEn.Worksheets[0];

                wsEn.Cells["A1"].Formula = "=TRUE()";
                wsEn.Cells["A2"].Formula = "=FALSE()";

                // Calculate formulas for the English workbook.
                wbEn.CalculateFormula(new CalculationOptions());

                string a1EnDisplay = wsEn.Cells["A1"].StringValue; // Expected: "TRUE"
                string a2EnDisplay = wsEn.Cells["A2"].StringValue; // Expected: "FALSE"

                bool a1EnOk = string.Equals(a1EnDisplay, "TRUE", StringComparison.OrdinalIgnoreCase);
                bool a2EnOk = string.Equals(a2EnDisplay, "FALSE", StringComparison.OrdinalIgnoreCase);

                Console.WriteLine();
                Console.WriteLine("=== Boolean Localization Validation (en-US) ===");
                Console.WriteLine($"A1 formula result (expected 'TRUE'):  '{a1EnDisplay}'  -> {(a1EnOk ? "PASS" : "FAIL")}");
                Console.WriteLine($"A2 formula result (expected 'FALSE'): '{a2EnDisplay}'  -> {(a2EnOk ? "PASS" : "FAIL")}");

                // ---------------------------------------------------------------
                // 7. Save the workbook for manual inspection (optional).
                // ---------------------------------------------------------------
                wb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine();
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
