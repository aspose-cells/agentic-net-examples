using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Path to the encrypted Excel file
        string inputPath = @"C:\Path\To\EncryptedWorkbook.xlsx";

        // Password to verify
        string password = "YourPassword";

        // Path for the resulting HTML file
        string outputPath = @"C:\Path\To\Workbook.html";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Input file not found: {inputPath}");

            // Load the workbook with the supplied password
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = password
            };
            Workbook workbook = new Workbook(inputPath, loadOptions);

            // Set HTML save options (optional customizations)
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportActiveWorksheetOnly = false, // export all worksheets
                ExportImagesAsBase64 = true         // embed images as Base64
                // ExportChartImageFormat property is not available in current API version
            };

            // Save the workbook as HTML
            workbook.Save(outputPath, htmlOptions);

            Console.WriteLine("Workbook successfully converted to HTML.");
        }
        catch (Exception ex)
        {
            // Handles incorrect password, missing file, and other runtime errors
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}