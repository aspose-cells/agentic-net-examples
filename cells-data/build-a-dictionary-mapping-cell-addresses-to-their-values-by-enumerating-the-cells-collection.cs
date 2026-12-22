using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

public class CellDictionaryBuilder
{
    /// <param name="filePath">Path to the Excel file to load.</param>
    /// <returns>A dictionary where the key is the cell address and the value is the cell's value.</returns>
    public Dictionary<string, object> BuildCellDictionary(string filePath)
    {
        // Load the workbook (uses the provided load rule)
        Workbook workbook = new Workbook(filePath);

        // Access the first worksheet (you can change the index as needed)
        Worksheet worksheet = workbook.Worksheets[0];

        // Get the Cells collection from the worksheet
        Cells cells = worksheet.Cells;

        // Prepare the dictionary to hold address-value pairs
        Dictionary<string, object> cellValues = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);

        // Enumerate all cells that contain data
        foreach (Cell cell in cells)
        {
            // cell.Name returns the address in "A1" format
            // cell.Value returns the underlying value (could be string, double, DateTime, etc.)
            cellValues[cell.Name] = cell.Value;
        }

        return cellValues;
    }
}

public class Program
{
    public static void Main(string[] args)
    {
        // Expect the Excel file path as the first argument
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: AsposeCellsRunner <ExcelFilePath>");
            return;
        }

        string filePath = args[0];

        // Prevent FileNotFoundException by checking existence first
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found - {filePath}");
            return;
        }

        try
        {
            var builder = new CellDictionaryBuilder();
            Dictionary<string, object> dict = builder.BuildCellDictionary(filePath);

            // Output a few entries for demonstration
            Console.WriteLine($"Total cells with data: {dict.Count}");
            int displayed = 0;
            foreach (var kvp in dict)
            {
                Console.WriteLine($"{kvp.Key}: {kvp.Value}");
                displayed++;
                if (displayed >= 10) break; // limit output
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}