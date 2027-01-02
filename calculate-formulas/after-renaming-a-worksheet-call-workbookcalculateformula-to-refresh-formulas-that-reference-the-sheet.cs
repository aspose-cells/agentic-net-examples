using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook with two worksheets.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();

            // First worksheet (default) will hold source data.
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "DataSheet";

            // Populate some numeric values.
            dataSheet.Cells["A1"].PutValue(100);
            dataSheet.Cells["A2"].PutValue(200);

            // Add a second worksheet that will contain formulas referencing DataSheet.
            int calcSheetIndex = workbook.Worksheets.Add();
            Worksheet calcSheet = workbook.Worksheets[calcSheetIndex];
            calcSheet.Name = "CalcSheet";

            // ------------------------------------------------------------
            // 2. Set formulas that reference the first sheet.
            // ------------------------------------------------------------
            // Note: Sheet names that contain no spaces do not need single quotes,
            // but we include them for clarity.
            calcSheet.Cells["B1"].Formula = "='DataSheet'!A1*2";
            calcSheet.Cells["B2"].Formula = "='DataSheet'!A2+50";

            // ------------------------------------------------------------
            // 3. Calculate formulas before renaming (baseline values).
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            Console.WriteLine("=== Before renaming ===");
            Console.WriteLine($"CalcSheet!B1 = {calcSheet.Cells["B1"].StringValue}");
            Console.WriteLine($"CalcSheet!B2 = {calcSheet.Cells["B2"].StringValue}");

            // ------------------------------------------------------------
            // 4. Rename the worksheet that is referenced by the formulas.
            // ------------------------------------------------------------
            dataSheet.Name = "RenamedSheet";

            // ------------------------------------------------------------
            // 5. Recalculate all formulas so that references to the renamed
            //    sheet are refreshed.
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            Console.WriteLine("\n=== After renaming and recalculation ===");
            Console.WriteLine($"CalcSheet!B1 = {calcSheet.Cells["B1"].StringValue}");
            Console.WriteLine($"CalcSheet!B2 = {calcSheet.Cells["B2"].StringValue}");

            // ------------------------------------------------------------
            // 6. Save the workbook to verify the result manually if desired.
            // ------------------------------------------------------------
            workbook.Save("RenamedSheetDemo.xlsx", SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}