using System;
using System.IO;
using Aspose.Cells;

namespace IncludeCommentsInHtmlDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate some cells with data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.25);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);

                // Add comments to a few cells
                int commentIndexA2 = sheet.Comments.Add("A2");
                sheet.Comments[commentIndexA2].Note = "Fresh and crispy apples.";
                int commentIndexB2 = sheet.Comments.Add("B2");
                sheet.Comments[commentIndexB2].Note = "Price per unit in USD.";
                int commentIndexA3 = sheet.Comments.Add("A3");
                sheet.Comments[commentIndexA3].Note = "Ripe bananas from Ecuador.";

                // Configure HTML save options to include comments
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    IsExportComments = true,               // include cell comments
                    ExportGridLines = true,                // optional: make the output clearer
                    ExportActiveWorksheetOnly = true,      // export only the sheet we edited
                    PageTitle = "Worksheet with Comments"
                };

                // Define output path
                string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "Output");
                Directory.CreateDirectory(outputDir);
                string htmlPath = Path.Combine(outputDir, "WorksheetWithComments.html");

                // Save the workbook as HTML with the configured options
                workbook.Save(htmlPath, htmlOptions);

                Console.WriteLine($"HTML file successfully saved to: {htmlPath}");
                Console.WriteLine("Open the file in a web browser to verify that cell comments are displayed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the HTML file:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}