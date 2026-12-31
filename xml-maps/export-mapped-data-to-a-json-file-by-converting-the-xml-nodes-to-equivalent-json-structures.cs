using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace ExportXmlMapToJson
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel workbook that contains an XML map.
            string excelFilePath = "SampleWithXmlMap.xlsx";

            // Path where the resulting JSON file will be saved.
            string jsonOutputPath = "ExportedData.json";

            try
            {
                // Ensure the source workbook exists.
                if (!File.Exists(excelFilePath))
                {
                    Console.WriteLine($"Error: The file \"{excelFilePath}\" was not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(excelFilePath);

                // Verify that at least one XML map exists.
                if (workbook.Worksheets.XmlMaps.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any XML maps.");
                    return;
                }

                // Use the first XML map for the export (just to confirm its presence).
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];
                Console.WriteLine($"Found XML map: \"{xmlMap.Name}\"");

                // Export the worksheet data linked to the XML map to JSON.
                Worksheet sheet = workbook.Worksheets[0];
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

                // Configure JSON export options if needed.
                JsonSaveOptions jsonOptions = new JsonSaveOptions
                {
                    ExportEmptyCells = true,
                    HasHeaderRow = true,
                    ExportNestedStructure = false
                };

                // Convert the range to a JSON string.
                string jsonContent = JsonUtility.ExportRangeToJson(usedRange, jsonOptions);

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(jsonOutputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write the JSON string to the output file.
                File.WriteAllText(jsonOutputPath, jsonContent);

                Console.WriteLine("Data has been successfully exported to JSON.");
                Console.WriteLine($"JSON file saved at: {Path.GetFullPath(jsonOutputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}