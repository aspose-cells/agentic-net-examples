using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Json;

namespace AsposeCellsJsonExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and access the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Put a DateTime value into a cell
                DateTime sampleDate = new DateTime(2023, 12, 31, 15, 45, 0);
                worksheet.Cells["A1"].PutValue(sampleDate);

                // Optionally add more data
                worksheet.Cells["B1"].PutValue("Sample Text");
                worksheet.Cells["C1"].PutValue(12345);

                // Configure JSON save options
                JsonSaveOptions jsonOptions = new JsonSaveOptions();
                // Note: In the current Aspose.Cells version, custom date format is not exposed via JsonSaveOptions.
                // The default ISO format will be used for DateTime values.

                // Define output file path
                string outputPath = "WorkbookExport.json";

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as JSON using the configured options
                workbook.Save(outputPath, jsonOptions);

                Console.WriteLine("Workbook successfully exported to JSON.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the JSON export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}