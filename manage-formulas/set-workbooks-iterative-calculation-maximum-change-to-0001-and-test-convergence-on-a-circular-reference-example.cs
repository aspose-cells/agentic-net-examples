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
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Set up a circular reference that converges:
            // A1 = (B1 + 10) / 2
            // B1 = (A1 + 10) / 2
            cells["A1"].Formula = "(B1+10)/2";
            cells["B1"].Formula = "(A1+10)/2";

            // Manual iterative calculation (since WorkbookSettings.Iteration is unavailable)
            const int maxIterations = 100;
            const double maxChange = 0.001;
            double prevA = 0.0, prevB = 0.0;

            for (int i = 0; i < maxIterations; i++)
            {
                workbook.CalculateFormula();

                double currentA = cells["A1"].DoubleValue;
                double currentB = cells["B1"].DoubleValue;

                double changeA = Math.Abs(currentA - prevA);
                double changeB = Math.Abs(currentB - prevB);
                double maxCurrentChange = Math.Max(changeA, changeB);

                // Convergence achieved
                if (maxCurrentChange <= maxChange)
                {
                    break;
                }

                prevA = currentA;
                prevB = currentB;
            }

            // Retrieve and display the results
            double a1Value = cells["A1"].DoubleValue;
            double b1Value = cells["B1"].DoubleValue;

            Console.WriteLine($"A1 = {a1Value}");
            Console.WriteLine($"B1 = {b1Value}");

            // Verify convergence (difference should be less than maxChange)
            double diff = Math.Abs(a1Value - b1Value);
            Console.WriteLine($"Difference between A1 and B1: {diff}");
            Console.WriteLine(diff <= maxChange
                ? "Convergence achieved within the specified maximum change."
                : "Convergence not achieved within the specified tolerance.");

            // Save the workbook to inspect the formulas and results
            string outputPath = "CircularReferenceIterative.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}