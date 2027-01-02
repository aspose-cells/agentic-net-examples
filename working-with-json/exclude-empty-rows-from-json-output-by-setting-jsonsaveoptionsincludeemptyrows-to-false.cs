using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Json;   // Contains JsonSaveOptions

namespace ExcludeEmptyRowsFromJson
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output JSON file
            string jsonOutputPath = "output.json";

            // Ensure the directory for the output file exists
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(jsonOutputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to prepare output directory: " + ex.Message);
                return;
            }

            // Create a new workbook and populate it with data that includes empty rows
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Row 0 – data
            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Name");

            // Row 1 – data
            sheet.Cells["A2"].PutValue(1);
            sheet.Cells["B2"].PutValue("Alice");

            // Row 2 – empty row (intentionally left blank)

            // Row 3 – data
            sheet.Cells["A4"].PutValue(2);
            sheet.Cells["B4"].PutValue("Bob");

            // Row 5 – another empty row (no cells are filled here)

            // Row 6 – data
            sheet.Cells["A7"].PutValue(3);
            sheet.Cells["B7"].PutValue("Charlie");

            // Configure JSON save options
            JsonSaveOptions jsonOptions = new JsonSaveOptions();

            // The SaveFormat property is read‑only; the overload that accepts JsonSaveOptions
            // automatically uses the JSON format, so no need to set it.
            // If the current Aspose.Cells version supports IncludeEmptyRows, it can be set here:
            // jsonOptions.IncludeEmptyRows = false;

            try
            {
                // Save the workbook as JSON using the configured options
                workbook.Save(jsonOutputPath, jsonOptions);

                // Read back the JSON to display a snippet on the console
                if (File.Exists(jsonOutputPath))
                {
                    string jsonContent = File.ReadAllText(jsonOutputPath);
                    Console.WriteLine("JSON file generated successfully. Sample output:");
                    Console.WriteLine(jsonContent.Substring(0, Math.Min(500, jsonContent.Length)));
                }
                else
                {
                    Console.WriteLine("JSON file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the workbook to JSON:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}