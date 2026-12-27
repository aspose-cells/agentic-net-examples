using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Set a formula in cell A1
            worksheet.Cells["A1"].Formula = "=SUM(1,2,3)";

            // Calculate all formulas in the workbook so that the result is available
            workbook.CalculateFormula();

            // Display the calculated value (ShowFormulas = false)
            worksheet.ShowFormulas = false;
            Console.WriteLine("ShowFormulas OFF (calculated value): " + worksheet.Cells["A1"].StringValue);

            // Toggle to show the formula text instead of the result
            worksheet.ShowFormulas = true;
            Console.WriteLine("ShowFormulas ON (formula text): " + worksheet.Cells["A1"].StringValue);

            // Save the workbook so you can open it in Excel and verify the setting
            string outputPath = "ShowFormulasDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred: " + ex.Message);
        }
    }
}