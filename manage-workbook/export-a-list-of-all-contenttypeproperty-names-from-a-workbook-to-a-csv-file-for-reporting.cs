using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program <inputWorkbookPath> [outputCsvPath]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".csv");

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);
            // Set the FileName property (helps with external references)
            workbook.FileName = inputPath;

            // Retrieve the collection of ContentTypeProperty objects
            ContentTypePropertyCollection contentTypeProperties = workbook.ContentTypeProperties;

            // Write the property names to a CSV file
            using (StreamWriter writer = new StreamWriter(outputPath, false))
            {
                // CSV header
                writer.WriteLine("Name");

                // Iterate through the collection and output each name
                for (int i = 0; i < contentTypeProperties.Count; i++)
                {
                    ContentTypeProperty property = contentTypeProperties[i];
                    // Ensure the name is safely quoted for CSV
                    string safeName = (property.Name ?? string.Empty).Replace("\"", "\"\"");
                    writer.WriteLine($"\"{safeName}\"");
                }
            }

            Console.WriteLine($"Export completed. {contentTypeProperties.Count} property name(s) written to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}