using System;
using Aspose.Cells;

namespace ShowFormulasDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Insert a sample formula into cell A1
                worksheet.Cells["A1"].Formula = "=SUM(10,20,30)";

                // Force calculation so the result is available
                workbook.CalculateFormula();

                // Display the calculated result (formulas hidden)
                worksheet.ShowFormulas = false;
                Console.WriteLine("ShowFormulas = false (Result): " + worksheet.Cells["A1"].StringValue);

                // Display the formula text itself (formulas shown)
                worksheet.ShowFormulas = true;
                Console.WriteLine("ShowFormulas = true (Formula): " + worksheet.Cells["A1"].StringValue);

                // Save the workbook so you can verify the view in Excel
                string outputFile = "ShowFormulasDemo.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputFile}'. Open it in Excel to see the formula view.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}