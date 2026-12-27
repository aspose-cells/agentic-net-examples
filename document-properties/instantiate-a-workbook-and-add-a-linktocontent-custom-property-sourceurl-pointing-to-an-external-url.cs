using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // URL to be stored in the custom property
            string sourceUrl = "https://example.com/source";

            // Add a custom property named "SourceUrl". 
            // Aspose.Cells infers the type from the value; for a link, a string is sufficient.
            workbook.CustomDocumentProperties.Add("SourceUrl", sourceUrl);

            // Define output file path
            string outputPath = "Result.xlsx";

            // Ensure the directory exists to avoid FileNotFoundException
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Handle any unexpected errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}