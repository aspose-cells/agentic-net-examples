using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Default file names; can be overridden via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        if (args.Length > 0)
        {
            inputPath = args[0];
        }
        if (args.Length > 1)
        {
            outputPath = args[1];
        }

        try
        {
            // Load the existing workbook from disk
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Assign a SUM formula to cell B2
            // The formula must start with '=' as per Aspose.Cells API
            Cell targetCell = worksheet.Cells["B2"];
            targetCell.Formula = "=SUM(A1:A10)";

            // Calculate formulas so that the result is stored in the cell
            workbook.CalculateFormula();

            // Save the modified workbook
            workbook.Save(outputPath);

            // Output confirmation and the calculated value
            Console.WriteLine($"Workbook loaded from '{inputPath}'.");
            Console.WriteLine($"Formula set in B2: {targetCell.Formula}");
            Console.WriteLine($"Calculated value in B2: {targetCell.StringValue}");
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors without suppressing them
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}