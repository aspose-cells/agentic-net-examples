using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Json;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet and give it a name
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "SampleData";

            // Insert date values as formatted strings to enforce custom JSON date format
            worksheet.Cells["A1"].PutValue(new DateTime(2023, 1, 15).ToString("yyyy-MM-dd"));
            worksheet.Cells["A2"].PutValue(new DateTime(2023, 2, 28).ToString("yyyy-MM-dd"));
            worksheet.Cells["A3"].PutValue(new DateTime(2023, 12, 31).ToString("yyyy-MM-dd"));

            // Configure JSON save options (no custom date format property in this version)
            JsonSaveOptions jsonOptions = new JsonSaveOptions();

            // Ensure the output directory exists
            string outputPath = "ExportedWorkbook.json";
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Export the workbook to JSON using the configured options
            workbook.Save(outputPath, jsonOptions);

            Console.WriteLine($"Workbook successfully exported to JSON at: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}