using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

class Program
{
    static void Main(string[] args)
    {
        // Path to the JSON file containing an array of objects
        const string jsonFilePath = "data.json";

        if (!File.Exists(jsonFilePath))
        {
            Console.WriteLine($"Error: JSON file not found at path '{jsonFilePath}'.");
            return;
        }

        string jsonContent;
        try
        {
            jsonContent = File.ReadAllText(jsonFilePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error reading JSON file: {ex.Message}");
            return;
        }

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Configure JSON import options
        JsonLayoutOptions options = new JsonLayoutOptions
        {
            // Treat the top‑level JSON array as a table (creates a header row and data rows)
            ArrayAsTable = true,

            // Convert numeric strings and date strings to proper Excel types
            ConvertNumericOrDate = true,

            // Optional: define how dates and numbers should be formatted in Excel
            DateFormat = "yyyy-MM-dd",
            NumberFormat = "#,##0.00",

            // Do not ignore titles; we want column headers generated from JSON property names
            IgnoreTitle = false,

            // Keep null values as empty cells
            IgnoreNull = false
        };

        try
        {
            // Import the JSON starting at cell A1 (row 0, column 0)
            JsonUtility.ImportData(jsonContent, cells, 0, 0, options);
            Console.WriteLine("JSON array imported successfully into the worksheet.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during JSON import: {ex.Message}");
            return;
        }

        // Adjust column widths for better visibility
        worksheet.AutoFitColumns();

        // Save the workbook
        const string outputFilePath = "output.xlsx";
        try
        {
            workbook.Save(outputFilePath);
            Console.WriteLine($"Workbook saved to '{outputFilePath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}