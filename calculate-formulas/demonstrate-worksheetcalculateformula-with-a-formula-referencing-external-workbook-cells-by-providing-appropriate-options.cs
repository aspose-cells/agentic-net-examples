using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // ---------- Create external workbook ----------
            Workbook externalWb = new Workbook();
            externalWb.Worksheets[0].Cells["B1"].PutValue(123);
            string externalPath = "External.xlsx";

            // Ensure the directory for the external file exists
            string externalDir = Path.GetDirectoryName(Path.GetFullPath(externalPath));
            if (!string.IsNullOrEmpty(externalDir) && !Directory.Exists(externalDir))
                Directory.CreateDirectory(externalDir);

            // Save the external workbook
            externalWb.Save(externalPath);

            // ---------- Create main workbook ----------
            Workbook mainWb = new Workbook();
            Worksheet ws = mainWb.Worksheets[0];

            // Set a formula that references a cell in the external workbook
            ws.Cells["A1"].Formula = "='[External.xlsx]Sheet1'!B1";

            // ---------- Configure calculation options ----------
            CalculationOptions calcOptions = new CalculationOptions
            {
                // Enable recursive calculation to resolve external references
                Recursive = true,
                // Ignore errors that may arise during calculation (optional)
                IgnoreError = true
            };

            // Perform the calculation for the entire workbook using the specified options
            mainWb.CalculateFormula(calcOptions);

            // Output the calculated result
            Console.WriteLine("Calculated value in A1: " + ws.Cells["A1"].StringValue);

            // Save the main workbook with the calculated result
            string resultPath = "Result.xlsx";

            // Ensure the directory for the result file exists
            string resultDir = Path.GetDirectoryName(Path.GetFullPath(resultPath));
            if (!string.IsNullOrEmpty(resultDir) && !Directory.Exists(resultDir))
                Directory.CreateDirectory(resultDir);

            mainWb.Save(resultPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}