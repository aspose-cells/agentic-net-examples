// Title: Toggle English and French function names in an Aspose.Cells workbook using Formula and FormulaLocal (C#)
// Common Searches: Aspose.Cells C# set custom globalization to use French function names with FormulaLocal | How to map SUM to SOMME in Aspose.Cells and switch back to English formulas | Using SettableGlobalizationSettings to localize formulas in a .NET Excel workbook | Toggle between localized and English formulas in Aspose.Cells without reopening the file | Save workbook after applying localized formulas with FormulaLocal in C#
// Tags: SettableGlobalizationSettings formula localization | FormulaLocal property Aspose.Cells C# | custom function name mapping SUM SOMME | toggle workbook globalization Aspose.Cells | localized Excel formulas .NET | save workbook with localized formulas Aspose.Cells

using System;
using Aspose.Cells;

namespace FormulaLocalToggleExample
{
    // The example creates a workbook, fills cells B1:B5 with numbers, and calculates a sum using the English function name via the Formula property. It then defines a custom SettableGlobalizationSettings that maps the English function SUM to the French name SOMME, applies the localized formula with FormulaLocal, and recalculates. After that, the workbook's globalization is reset to the default English settings, a second FormulaLocal call uses the English name again, and the workbook is saved, demonstrating how to toggle between English and localized function names in Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and fill some sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Fill B1:B5 with numbers 1..5
            for (int i = 0; i < 5; i++)
            {
                cells[i, 1].PutValue(i + 1); // column B (index 1)
            }

            // -----------------------------------------------------------------
            // 2. Use the standard (English) function name with the Formula property.
            // -----------------------------------------------------------------
            Cell resultCellEn = cells[0, 2]; // C1 will hold the result
            resultCellEn.Formula = "=SUM(B1:B5)";

            // Calculate and display the result.
            workbook.CalculateFormula();
            Console.WriteLine("=== Using English function name (Formula) ===");
            Console.WriteLine($"C1 Formula : {resultCellEn.Formula}");
            Console.WriteLine($"C1 Value   : {resultCellEn.Value}");

            // -----------------------------------------------------------------
            // 3. Switch to a custom globalization where SUM is localized as "SOMME".
            // -----------------------------------------------------------------
            SettableGlobalizationSettings customSettings = new SettableGlobalizationSettings();
            // Map the standard English name "SUM" to the French name "SOMME".
            // The third argument (bidirectional) makes the mapping work both ways.
            customSettings.SetLocalFunctionName("SUM", "SOMME", true);
            workbook.Settings.GlobalizationSettings = customSettings;

            // -----------------------------------------------------------------
            // 4. Use the localized function name with the FormulaLocal property.
            // -----------------------------------------------------------------
            Cell resultCellLocal = cells[1, 2]; // C2 will hold the result
            // Note: FormulaLocal expects the formula string without the leading '='
            // when using Aspose.Cells, but both with or without '=' are accepted.
            resultCellLocal.FormulaLocal = "=SOMME(B1:B5)";

            // Re‑calculate the workbook.
            workbook.CalculateFormula();

            Console.WriteLine("\n=== Using localized function name (FormulaLocal) ===");
            Console.WriteLine($"C2 FormulaLocal : {resultCellLocal.FormulaLocal}");
            // The Formula property always returns the English name, even though we set it locally.
            Console.WriteLine($"C2 Formula (English) : {resultCellLocal.Formula}");
            Console.WriteLine($"C2 Value      : {resultCellLocal.Value}");

            // -----------------------------------------------------------------
            // 5. Toggle back to the default globalization (English) and use FormulaLocal again.
            // -----------------------------------------------------------------
            workbook.Settings.GlobalizationSettings = new GlobalizationSettings(); // default (en-US)

            Cell resultCellBack = cells[2, 2]; // C3 will hold the result
            // After resetting globalization, FormulaLocal expects English names again.
            resultCellBack.FormulaLocal = "=SUM(B1:B5)";
            workbook.CalculateFormula();

            Console.WriteLine("\n=== Toggled back to default (English) using FormulaLocal ===");
            Console.WriteLine($"C3 FormulaLocal : {resultCellBack.FormulaLocal}");
            Console.WriteLine($"C3 Formula (English) : {resultCellBack.Formula}");
            Console.WriteLine($"C3 Value      : {resultCellBack.Value}");

            // -----------------------------------------------------------------
            // 6. Save the workbook to verify the formulas stored in the file.
            // -----------------------------------------------------------------
            string outFile = "FormulaLocalToggleDemo.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
        }
    }
}
