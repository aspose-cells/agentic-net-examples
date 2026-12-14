// Title: C# program to calculate all formulas and read the resulting value of cell E3 from an Excel workbook using Aspose.Cells
// Common Searches: Aspose.Cells C# evaluate all formulas and get cell E3 value | how to retrieve the calculated result of a specific Excel cell after workbook.CalculateFormula in .NET | C# read numeric or date result from cell E3 in input.xlsx with Aspose.Cells | display formula outcome of Excel cell E3 using Aspose.Cells for .NET
// Tags: calculate workbook formulas Aspose.Cells | read cell value after calculation .NET | convert Excel cell object to string C# | handle numeric and datetime cell types Aspose.Cells | load workbook from file path Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel file (defaulting to input.xlsx), forces full formula recalculation with workbook.CalculateFormula(), accesses the first worksheet, retrieves cell E3, determines its runtime type, formats the value appropriately (numeric, DateTime, or string), and prints the final calculated result to the console.
class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file to process.
        // If a path is supplied as a command‑line argument it is used,
        // otherwise the program looks for "input.xlsx" in the current directory.
        string filePath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: The file \"{filePath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(filePath);

            // Force calculation of all formulas in the workbook.
            // This ensures that any dependent formulas are evaluated
            // before we read the value of cell E3.
            workbook.CalculateFormula();

            // Access the first worksheet (index 0). Adjust if a different
            // sheet is required.
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve cell E3.
            Cell cellE3 = worksheet.Cells["E3"];

            // The Value property returns the calculated result as an object.
            // It may be null, a numeric type, a string, a DateTime, etc.
            object rawValue = cellE3.Value;

            // Convert the raw value to a readable string.
            string displayValue;
            if (rawValue == null)
            {
                displayValue = "null";
            }
            else if (rawValue is double || rawValue is int || rawValue is decimal || rawValue is float)
            {
                // Use invariant culture for consistent numeric formatting.
                displayValue = Convert.ToDouble(rawValue).ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            else if (rawValue is DateTime dt)
            {
                displayValue = dt.ToString("o"); // ISO 8601 format
            }
            else
            {
                displayValue = rawValue.ToString();
            }

            Console.WriteLine($"Calculated value of cell E3: {displayValue}");
        }
        catch (Exception ex)
        {
            // Any exception (e.g., corrupted file, unsupported formula) is reported.
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}
