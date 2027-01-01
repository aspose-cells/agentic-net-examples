// Title: C# program to validate all formulas in an Excel workbook and report error cells or circular references using Aspose.Cells
// Common Searches: how to detect circular references in an Excel file with Aspose.Cells C# | Aspose.Cells C# scan workbook for #DIV/0! and other formula errors | C# code to calculate all formulas and list cells containing errors using Aspose.Cells | validate formulas across all worksheets in .NET with Aspose.Cells | retrieve error cell addresses after formula calculation in Aspose.Cells for .NET
// Tags: calculate formulas Aspose.Cells C# | circular reference detection Aspose.Cells | enumerate error cells Aspose.Cells | Excel workbook formula validation .NET | scan worksheets for formula errors Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, runs CalculateFormula to evaluate every formula (capturing any circular‑reference exceptions), then iterates through all worksheets and cells to find cells whose value type is an error (e.g., #DIV/0!, #REF!). It prints each error cell's sheet name, address, and error text, and reports when no errors are found.
class Program
{
    static void Main(string[] args)
    {
        // Determine the input workbook path.
        string inputPath = (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            ? args[0]
            : "input.xlsx";

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Calculate all formulas. Any circular reference will throw an exception.
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Formula calculation completed successfully.");
            }
            catch (Exception calcEx)
            {
                Console.WriteLine($"Formula calculation error: {calcEx.Message}");
            }

            // Scan cells for error values (e.g., #DIV/0!, #REF!, etc.).
            Console.WriteLine("\nScanning cells for error values...");
            bool anyCellErrors = false;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                foreach (Cell cell in cells)
                {
                    if (cell.Type == CellValueType.IsError)
                    {
                        anyCellErrors = true;
                        Console.WriteLine($"- Sheet: {sheet.Name}, Cell: {cell.Name}, Error: {cell.StringValue}");
                    }
                }
            }

            if (!anyCellErrors)
            {
                Console.WriteLine("No error values found in cells.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}
