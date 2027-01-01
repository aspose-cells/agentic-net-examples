using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file to process.
        // If a path is supplied as a command‑line argument it is used,
        // otherwise the program looks for "input.xlsx" in the current directory.
        string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(workbookPath);

            // Evaluate all formulas in the entire workbook.
            // This method respects inter‑worksheet dependencies.
            workbook.CalculateFormula();

            // Access the first worksheet (index 0). Adjust if a different sheet is required.
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve the cell G10.
            Cell cellG10 = worksheet.Cells["G10"];

            // Get the calculated value. The Value property returns the underlying .NET object.
            object calculatedValue = cellG10.Value;

            // Prepare a readable representation.
            string output = calculatedValue != null ? calculatedValue.ToString() : "null";

            Console.WriteLine($"Calculated value of G10: {output}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
        }
    }
}