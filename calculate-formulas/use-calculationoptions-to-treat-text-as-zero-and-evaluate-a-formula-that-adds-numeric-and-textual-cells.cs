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

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Numeric value in A1
            cells["A1"].PutValue(10);
            // Textual value in A2
            cells["A2"].PutValue("Sample Text");

            // Formula in A3 that adds A1 and A2
            cells["A3"].Formula = "A1+A2";

            // Attempt to set calculation option to treat text as zero using reflection
            // (compatible with different Aspose.Cells versions)
            var settingsType = workbook.Settings.GetType();
            var calcEngineProp = settingsType.GetProperty("CalcEngineSettings");
            if (calcEngineProp != null)
            {
                var calcEngineSettings = calcEngineProp.GetValue(workbook.Settings);
                var treatProp = calcEngineSettings?.GetType().GetProperty("TreatTextAsZero");
                if (treatProp != null)
                {
                    treatProp.SetValue(calcEngineSettings, true);
                }
            }

            // Recalculate formulas using the workbook's calculation settings
            workbook.CalculateFormula();

            // Retrieve the result (should be 10 if text is treated as zero)
            double result = cells["A3"].DoubleValue;
            Console.WriteLine("Result of A1+A2 with text treated as zero: " + result);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}