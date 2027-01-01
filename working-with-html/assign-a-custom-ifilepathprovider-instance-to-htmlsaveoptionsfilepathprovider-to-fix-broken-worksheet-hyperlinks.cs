using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlFilePathProviderDemo
{
    // Custom implementation of IFilePathProvider to control the file paths of generated resources
    // (e.g., images, CSS files) when saving a workbook to HTML. This also helps fix broken
    // worksheet hyperlinks by ensuring that the referenced files are placed in the expected
    // locations.
    public class CustomFilePathProvider : IFilePathProvider
    {
        // Returns the full path for a resource file (e.g., image, CSS) based on the original name
        // and the worksheet index. This method is called for each worksheet‑specific resource.
        public string GetFilePath(string originalFilePath, int sheetIndex)
        {
            // Ensure the output directory exists
            string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "HtmlOutput");
            if (!Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            // Build a new file name that includes the sheet index to avoid collisions
            string fileName = $"sheet{sheetIndex}_{Path.GetFileName(originalFilePath)}";

            // Return the full path where Aspose.Cells should write the resource
            return Path.Combine(outputDir, fileName);
        }

        // Returns the full path for a resource that is not worksheet‑specific (e.g., shared CSS).
        public string GetFullName(string originalFilePath)
        {
            // Ensure the output directory exists
            string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "HtmlOutput");
            if (!Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            // Use the original file name without modification
            return Path.Combine(outputDir, Path.GetFileName(originalFilePath));
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and add some data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate cells
                sheet.Cells["A1"].PutValue("Welcome to Aspose.Cells HTML export demo.");
                sheet.Cells["A2"].PutValue("Click the link below:");
                sheet.Cells["A3"].PutValue("Aspose.Cells Home Page");

                // 2. Add a hyperlink to cell A3 (row 2, column 0)
                // Use the overload that matches the current Aspose.Cells version
                sheet.Hyperlinks.Add("https://www.aspose.com/cells/net", 2, 0, "Aspose.Cells");

                // 3. Configure HtmlSaveOptions
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Use the custom file path provider to control where images, CSS, etc. are saved
                    FilePathProvider = new CustomFilePathProvider(),

                    // Export images as separate files (not base64) to demonstrate the provider usage
                    ExportImagesAsBase64 = false,

                    // Export worksheet CSS separately to see the provider handling multiple files
                    ExportWorksheetCSSSeparately = true
                };

                // 4. Define the output HTML file path
                string outputHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "HtmlOutput", "DemoWorkbook.html");

                // Ensure the directory for the HTML file exists
                string htmlDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(htmlDir) && !Directory.Exists(htmlDir))
                    Directory.CreateDirectory(htmlDir);

                // 5. Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine("Workbook successfully saved as HTML:");
                Console.WriteLine($"HTML file: {outputHtmlPath}");
                Console.WriteLine("Generated resource files are located in the same 'HtmlOutput' folder.");
                Console.WriteLine("Open the HTML file in a browser and verify that the hyperlink works.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output the full exception details
                Console.WriteLine("An error occurred during the HTML export process:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}