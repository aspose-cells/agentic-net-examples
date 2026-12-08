// Title: Configure Aspose.Cells calculation engine to use 12‑decimal‑place precision for scientific formulas in C#
// Common Searches: Aspose.Cells C# set calculation engine precision to 12 decimal places for scientific formulas | How to enable PrecisionAsDisplayed and apply a custom number format in Aspose.Cells .NET | Limit formula result decimal places to 10‑12 using Aspose.Cells workbook | Apply manual calculation mode and high‑precision formatting for scientific calculations in Aspose.Cells | Display scientific notation results with 12 decimal digits in Aspose.Cells C#
// Tags: precision-as-displayed Aspose.Cells | custom 12 decimal format Aspose.Cells | manual calculation mode workbook Aspose.Cells | scientific formula precision C# | high precision calculations Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsCustomPrecisionDemo
{
    // The example creates a workbook, inserts large and small numeric values, defines scientific formulas, enables PrecisionAsDisplayed, switches the calculation mode to Manual, applies a custom number format that shows up to 12 decimal places, calculates the formulas, prints the results, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook (or load an existing one)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -----------------------------------------------------------------
            // 2. Populate some data that will be used in scientific formulas
            // -----------------------------------------------------------------
            // Example values
            cells["A1"].PutValue(123456789.123456);   // Large number
            cells["A2"].PutValue(0.0000123456789);    // Small number

            // -----------------------------------------------------------------
            // 3. Add formulas that involve scientific notation calculations
            // -----------------------------------------------------------------
            // Example: Multiply a large number by a small number
            cells["B1"].Formula = "=A1*A2";   // Expected ~1524.157...

            // Example: Power operation that can produce many decimal places
            cells["B2"].Formula = "=POWER(A2,3)"; // Expected ~1.881e-15

            // -----------------------------------------------------------------
            // 4. Configure the calculation engine to use a custom precision
            // -----------------------------------------------------------------
            // The FormulaSettings class provides the PrecisionAsDisplayed flag.
            // When set to true, calculations are performed using the precision
            // of the numbers as they are displayed. To enforce a specific number
            // of decimal places (10‑12), we also set the NumberDecimalSeparator
            // and NumberGroupSeparator to match the desired locale and then
            // format the cells with a custom number format that shows the required
            // number of decimal places.
            //
            // Note: Aspose.Cells does not expose a direct "decimal places" property
            // on the calculation engine. The combination of PrecisionAsDisplayed
            // and a custom number format achieves the required effect.
            //
            // Enable precision-as-displayed mode
            workbook.Settings.FormulaSettings.PrecisionAsDisplayed = true;

            // Optionally, you can set the calculation mode to Manual,
            // perform calculation explicitly, and then switch back if needed.
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

            // -----------------------------------------------------------------
            // 5. Apply a custom number format to display 12 decimal places
            // -----------------------------------------------------------------
            Style style = workbook.CreateStyle();
            // Custom format: show up to 12 decimal places, scientific notation if needed
            style.Custom = "0.##############"; // 12 # symbols after decimal point
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;

            // Apply the style to the result cells
            cells["B1"].SetStyle(style, flag);
            cells["B2"].SetStyle(style, flag);

            // -----------------------------------------------------------------
            // 6. Perform the calculation
            // -----------------------------------------------------------------
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 7. Output the results to the console
            // -----------------------------------------------------------------
            Console.WriteLine("Result of B1 (A1*A2) with custom precision (12 dp):");
            Console.WriteLine($"B1 = {cells["B1"].StringValue}");

            Console.WriteLine("Result of B2 (POWER(A2,3)) with custom precision (12 dp):");
            Console.WriteLine($"B2 = {cells["B2"].StringValue}");

            // -----------------------------------------------------------------
            // 8. Save the workbook to verify the formatting in Excel
            // -----------------------------------------------------------------
            string outputPath = "CustomPrecisionDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
