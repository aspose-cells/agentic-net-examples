// Title: C# example: catch malformed JSON exceptions when importing JSON with Aspose.Cells JsonUtility.ImportData
// Common Searches: how to handle malformed JSON exception using Aspose.Cells JsonUtility in C# | catch JsonUtility.ImportData errors for invalid JSON files in .NET | Aspose.Cells JSON import error handling example C# | try-catch JsonUtility.Load exception when reading JSON for Excel conversion | validate JSON before using Aspose.Cells JsonUtility.ImportData in C#
// Tags: Aspose.Cells JsonUtility ImportData exception handling | C# invalid JSON handling for Excel import | JSON to XLSX conversion Aspose.Cells | Aspose.Cells JSON import exception management | pre‑import JSON validation C# Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace AsposeCellsJsonImportDemo
{
    // The sample checks that a JSON file exists, reads its content, and configures JsonLayoutOptions before calling JsonUtility.ImportData to load the data into the first worksheet of a new Workbook. The import call is wrapped in a try‑catch block that captures exceptions caused by malformed JSON or other import issues and writes the error to the console. After a successful import, the workbook is saved as an XLSX file with its own error handling for the save operation.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the JSON file to be imported.
            string jsonFilePath = "input.json";

            // Verify that the JSON file exists.
            if (!File.Exists(jsonFilePath))
            {
                Console.WriteLine($"Error: The JSON file \"{jsonFilePath}\" was not found.");
                return;
            }

            string jsonContent;
            try
            {
                // Read the entire JSON file into a string.
                jsonContent = File.ReadAllText(jsonFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading the JSON file: {ex.Message}");
                return;
            }

            // Create a new workbook and get the first worksheet's cells.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Configure JSON import options.
            JsonLayoutOptions importOptions = new JsonLayoutOptions
            {
                IgnoreNull = true,
                ArrayAsTable = true
            };

            try
            {
                // Import JSON data into the worksheet starting at cell A1.
                JsonUtility.ImportData(jsonContent, cells, 0, 0, importOptions);
                Console.WriteLine("JSON data imported successfully.");

                // Save the workbook.
                string outputPath = "ImportedFromJson.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving the workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                // Handles malformed JSON and any other import errors.
                Console.WriteLine("An error occurred during JSON import:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
