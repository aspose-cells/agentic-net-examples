using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ExportWorksheetTabIds
{
    // Simple DTO to hold worksheet information for JSON serialization
    public class WorksheetInfo
    {
        public string Name { get; set; }
        public int TabId { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExportWorksheetTabIds <input_excel_path> <output_json_path>");
                return;
            }

            string excelPath = args[0];
            string jsonPath = args[1];

            // Verify that the Excel file exists
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The Excel file '{excelPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(excelPath))
                {
                    // Prepare a list to hold each worksheet's TabId information
                    List<WorksheetInfo> sheetInfos = new List<WorksheetInfo>();

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Capture the name and TabId
                        WorksheetInfo info = new WorksheetInfo
                        {
                            Name = sheet.Name,
                            TabId = sheet.TabId
                        };
                        sheetInfos.Add(info);
                    }

                    // Serialize the list to JSON with indentation for readability
                    JsonSerializerOptions options = new JsonSerializerOptions
                    {
                        WriteIndented = true
                    };
                    string jsonContent = JsonSerializer.Serialize(sheetInfos, options);

                    // Ensure the output directory exists
                    string outputDir = Path.GetDirectoryName(jsonPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Write JSON to the specified file
                    File.WriteAllText(jsonPath, jsonContent);
                    Console.WriteLine($"Successfully exported TabId data to '{jsonPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}