using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // NOTE: In some older Aspose.Cells versions the CalcMode property may not be available.
            // The default calculation mode is Automatic, which still allows manual triggering via CalculateFormula().
            // If the property exists, you can uncomment the following line:
            // workbook.Settings.CalcMode = CalcMode.Manual;

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate cells with data
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);

            // Insert a formula that adds A1 and A2
            sheet.Cells["A3"].Formula = "=A1+A2";

            // At this point, because calculation mode may be Manual, the formula might not be evaluated yet.
            // The Value property will be null (or default) until we explicitly calculate.
            object valueBeforeCalc = sheet.Cells["A3"].Value;
            Console.WriteLine("Before CalculateFormula, A3 Value: " + (valueBeforeCalc ?? "null"));

            // Trigger formula calculation manually
            workbook.CalculateFormula();

            // After calculation, the cell should contain the computed result (30).
            object valueAfterCalc = sheet.Cells["A3"].Value;
            Console.WriteLine("After CalculateFormula, A3 Value: " + valueAfterCalc);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}