using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the input workbook path.
        // If a path is supplied as a command‑line argument it will be used,
        // otherwise the program expects a file named "input.xlsx" in the same folder.
        string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(workbookPath))
        {
            Console.Error.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);

            // Calculate all formulas in the entire workbook.
            // This method evaluates every formula cell across all worksheets.
            workbook.CalculateFormula();

            // Access the first worksheet (or you can select a specific one by name/index).
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve the calculated value of cell G10.
            // The Value property returns the underlying .NET object (double, string, DateTime, etc.).
            // For display purposes we use the StringValue which formats the value as it appears in Excel.
            Cell targetCell = worksheet.Cells["G10"];
            object rawValue = targetCell.Value;
            string displayValue = targetCell.StringValue;

            // Output the results.
            Console.WriteLine($"Cell G10 raw value type: {rawValue?.GetType().Name ?? "null"}");
            Console.WriteLine($"Cell G10 raw value: {rawValue ?? "null"}");
            Console.WriteLine($"Cell G10 displayed value: {displayValue}");
        }
        catch (Exception ex)
        {
            // Any exception (e.g., file format issues, calculation errors) is reported.
            Console.Error.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}