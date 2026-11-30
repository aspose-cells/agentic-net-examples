// Title: Validate that named‑range formulas retain correct references after applying German localization with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# verify named range works after setting German localization | how to map SUM to SUMME using SettableGlobalizationSettings in Aspose.Cells | test that a named range formula keeps correct references when source data changes in Aspose.Cells | example of German function name translation for formulas in Aspose.Cells .NET | validate SUMME formula uses a named range after applying German localization in C#
// Tags: Aspose.Cells German function mapping | named range localization integrity | SettableGlobalizationSettings formula translation | C# validate named range after data update | Aspose.Cells workbook localization example

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a workbook, defines a named range "MyRange" pointing to A1:A3, evaluates an English SUM formula and a German SUMME formula after mapping the function name via SettableGlobalizationSettings, modifies the source cells, recalculates to confirm the named range still resolves correctly, and saves the workbook for inspection.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate some data in A1:A3
            cells["A1"].PutValue(1);
            cells["A2"].PutValue(2);
            cells["A3"].PutValue(3);

            // Define a named range "MyRange" that refers to A1:A3
            int nameIndex = workbook.Worksheets.Names.Add("MyRange");
            Name myRange = workbook.Worksheets.Names[nameIndex];
            // Use absolute references and include sheet name to avoid ambiguity
            myRange.RefersTo = "='Sheet1'!$A$1:$A$3";

            // -----------------------------------------------------------------
            // 1. Verify formula with English function name (SUM)
            // -----------------------------------------------------------------
            cells["B1"].Formula = "=SUM(MyRange)";
            workbook.CalculateFormula();

            double englishResult = GetNumericCellValue(cells["B1"]);
            Console.WriteLine($"English formula result (SUM): {englishResult}");

            if (Math.Abs(englishResult - 6) > 0.0001)
                Console.WriteLine("ERROR: English formula produced an unexpected result.");

            // -----------------------------------------------------------------
            // 2. Apply German localization (SUM -> SUMME) and verify formula
            // -----------------------------------------------------------------
            SettableGlobalizationSettings germanSettings = new SettableGlobalizationSettings();
            // Map the standard English function name "SUM" to the German name "SUMME"
            germanSettings.SetLocalFunctionName("SUM", "SUMME", true);
            workbook.Settings.GlobalizationSettings = germanSettings;

            // Use the German function name in a new cell
            cells["B2"].Formula = "=SUMME(MyRange)";
            workbook.CalculateFormula();

            double germanResult = GetNumericCellValue(cells["B2"]);
            Console.WriteLine($"German formula result (SUMME): {germanResult}");

            if (Math.Abs(germanResult - 6) > 0.0001)
                Console.WriteLine("ERROR: German formula produced an unexpected result.");

            // -----------------------------------------------------------------
            // 3. Change underlying data to ensure the named range still points correctly
            // -----------------------------------------------------------------
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["A3"].PutValue(30);
            workbook.CalculateFormula();

            double updatedEnglish = GetNumericCellValue(cells["B1"]);
            double updatedGerman = GetNumericCellValue(cells["B2"]);
            Console.WriteLine($"After data change - English result: {updatedEnglish}, German result: {updatedGerman}");

            if (Math.Abs(updatedEnglish - 60) > 0.0001 || Math.Abs(updatedGerman - 60) > 0.0001)
                Console.WriteLine("ERROR: Named‑range reference broke after localization.");
            else
                Console.WriteLine("SUCCESS: Named‑range reference maintained correctly after German localization.");

            // Save the workbook for manual inspection (optional)
            string outputPath = "NamedRangeLocalizationDemo.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }

    // Helper method to safely retrieve a numeric value from a cell
    private static double GetNumericCellValue(Cell cell)
    {
        if (cell.Type == CellValueType.IsNumeric)
            return cell.DoubleValue;

        Console.WriteLine($"Cell {cell.Name} does not contain a numeric value. Current value: {cell.StringValue}");
        return double.NaN;
    }
}
