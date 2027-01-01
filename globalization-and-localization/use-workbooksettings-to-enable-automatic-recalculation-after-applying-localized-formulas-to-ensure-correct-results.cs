// Title: Enable automatic recalculation for localized formulas using Workbook.Settings in Aspose.Cells for .NET
// Common Searches: Aspose.Cells set workbook region to German and enable automatic formula calculation in C# | How to apply a localized SUMME formula with automatic recalculation in Aspose.Cells | Enable automatic recalculation after changing Workbook.Settings.Region in Aspose.Cells .NET | C# example of using Workbook.Settings to activate automatic calculation for localized functions | Force immediate formula evaluation after setting German locale in Aspose.Cells workbook
// Tags: Workbook.Settings region localization Aspose.Cells | enable automatic calculation mode Aspose.Cells | German locale SUMME function example | set calculation mode to Automatic | save workbook with localized formulas Xlsx

using System;
using Aspose.Cells;

// Creates a new workbook, sets the region to Germany so formulas use German names, switches the calculation mode to Automatic, writes sample data, inserts the German SUMME formula, triggers calculation, outputs the result, and saves the workbook as LocalizedFormulaAutoCalc.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // -----------------------------------------------------------------
            // 2. Set the workbook region to a locale that uses different
            //    function names (e.g., German). This makes the formula parser
            //    expect localized function names.
            // -----------------------------------------------------------------
            workbook.Settings.Region = CountryCode.Germany; // German locale

            // -----------------------------------------------------------------
            // 3. Enable automatic recalculation for the workbook.
            //    When CalculationMode is Automatic, any change to a cell that
            //    contains a formula triggers a recalculation of dependent cells.
            // -----------------------------------------------------------------
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

            // -----------------------------------------------------------------
            // 4. Populate some data and apply a localized formula.
            //    In German the SUM function is called "SUMME".
            // -----------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["A3"].PutValue(30);

            // Apply the localized formula.
            cells["B1"].Formula = "=SUMME(A1:A3)";

            // -----------------------------------------------------------------
            // 5. Force an immediate calculation to demonstrate that the
            //    automatic mode works (optional – saving also triggers it).
            // -----------------------------------------------------------------
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 6. Output the calculated result.
            // -----------------------------------------------------------------
            Console.WriteLine("Calculated result of localized formula in B1: " + cells["B1"].StringValue);

            // -----------------------------------------------------------------
            // 7. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "LocalizedFormulaAutoCalc.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            // Any unexpected errors are reported to the console.
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
