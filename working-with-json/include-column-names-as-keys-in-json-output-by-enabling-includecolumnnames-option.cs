using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

class Program
{
    static void Main()
    {
        try
        {
            // Path where the resulting JSON file will be saved
            string outputJsonPath = "ExportedData_WithColumnNames.json";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data with a header row (column names)
            sheet.Cells["A1"].PutValue("Name");
            sheet.Cells["B1"].PutValue("Age");
            sheet.Cells["C1"].PutValue("City");

            sheet.Cells["A2"].PutValue("John");
            sheet.Cells["B2"].PutValue(28);
            sheet.Cells["C2"].PutValue("New York");

            sheet.Cells["A3"].PutValue("Emma");
            sheet.Cells["B3"].PutValue(34);
            sheet.Cells["C3"].PutValue("London");

            sheet.Cells["A4"].PutValue("Liu");
            sheet.Cells["B4"].PutValue(23);
            sheet.Cells["C4"].PutValue("Beijing");

            // Use Aspose.Cells.Range to avoid ambiguity with System.Range
            Aspose.Cells.Range exportRange = sheet.Cells.CreateRange("A1:C4");

            // Configure JSON export options:
            // - HasHeaderRow = true to use column names as keys
            // - Indent = "    " for pretty‑print formatting
            JsonSaveOptions jsonOptions = new JsonSaveOptions
            {
                HasHeaderRow = true,
                Indent = "    "
            };

            // Export the range to a JSON string
            string jsonResult = JsonUtility.ExportRangeToJson(exportRange, jsonOptions);

            // Write the JSON string to a file
            File.WriteAllText(outputJsonPath, jsonResult);

            // Output to console for verification
            Console.WriteLine("JSON export completed successfully.");
            Console.WriteLine($"File saved at: {Path.GetFullPath(outputJsonPath)}");
            Console.WriteLine();
            Console.WriteLine("Exported JSON content:");
            Console.WriteLine(jsonResult);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}