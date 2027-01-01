using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace JsonImportExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths relative to the executable directory
            string currentDir = Directory.GetCurrentDirectory();
            string jsonFilePath = Path.Combine(currentDir, "input.json");
            string outputFilePath = Path.Combine(currentDir, "output.xlsx");

            try
            {
                // Verify that the JSON file exists
                if (!File.Exists(jsonFilePath))
                {
                    Console.WriteLine($"Error: JSON input file not found at '{jsonFilePath}'.");
                    return;
                }

                // Read the entire JSON content
                string jsonContent = File.ReadAllText(jsonFilePath);

                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Use the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure JSON import options
                JsonLayoutOptions options = new JsonLayoutOptions
                {
                    // Treat JSON arrays as tables so that columns are created automatically
                    ArrayAsTable = true,

                    // Convert numeric strings and date strings to proper Excel types
                    ConvertNumericOrDate = true,

                    // Optional: set date and number formats if needed
                    DateFormat = "yyyy-MM-dd",
                    NumberFormat = "#,##0.00"
                };

                // Import the JSON data starting at cell A1 (row 0, column 0)
                // The method returns an array of column indexes that were created; we ignore it here
                JsonUtility.ImportData(jsonContent, worksheet.Cells, 0, 0, options);

                // Auto‑fit columns for better readability
                worksheet.AutoFitColumns();

                // Save the workbook to the specified output file
                workbook.Save(outputFilePath, SaveFormat.Xlsx);

                Console.WriteLine($"JSON data successfully imported and saved to '{outputFilePath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred during JSON import:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}