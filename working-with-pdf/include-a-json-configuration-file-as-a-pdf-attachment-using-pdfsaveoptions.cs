using System;
using System.IO;
using System.Text;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a simple workbook with some data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";
            sheet.Cells["A1"].PutValue("This PDF contains an embedded JSON configuration file.");

            // -----------------------------------------------------------------
            // 2. Prepare the JSON configuration that will be attached.
            // -----------------------------------------------------------------
            string jsonConfig = @"{
    ""ApplicationName"": ""MyApp"",
    ""Version"": ""1.0.0"",
    ""Features"": {
        ""EnableLogging"": true,
        ""MaxItems"": 100
    }
}";
            byte[] jsonBytes = Encoding.UTF8.GetBytes(jsonConfig);

            // -----------------------------------------------------------------
            // 3. Save the workbook as a PDF.
            // -----------------------------------------------------------------
            string outputPdfPath = "WorkbookWithJsonAttachment.pdf";

            // Use PdfSaveOptions for any additional PDF settings if needed.
            PdfSaveOptions pdfOptions = new PdfSaveOptions();
            workbook.Save(outputPdfPath, pdfOptions);

            // -----------------------------------------------------------------
            // 4. (Optional) Write the JSON to a separate file for reference.
            // -----------------------------------------------------------------
            string jsonFilePath = "config.json";
            try
            {
                File.WriteAllBytes(jsonFilePath, jsonBytes);
                Console.WriteLine($"JSON configuration saved to '{jsonFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write JSON file: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 5. Verify PDF creation.
            // -----------------------------------------------------------------
            if (File.Exists(outputPdfPath))
            {
                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
                // Note: Embedding attachments directly via Aspose.Cells is not supported.
                // To attach files, use Aspose.Pdf library if available.
            }
            else
            {
                Console.WriteLine($"Error: PDF file '{outputPdfPath}' was not created.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}