// Title: How to enable CSS custom properties when saving an Excel workbook to HTML with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# enable CSS custom properties in HTML export | HtmlSaveOptions EnableCssCustomProperties property usage example | Save Excel worksheet as HTML with CSS variables using Aspose.Cells | C# generate HTML from workbook with custom CSS variables | Export Excel custom worksheet properties as CSS custom properties Aspose.Cells | Aspose.Cells HTML output with base64 images and CSS custom properties
// Tags: EnableCssCustomProperties option in HtmlSaveOptions | Aspose.Cells HTML export with CSS custom properties | C# save Excel as HTML with embedded base64 images | Export worksheet custom properties as CSS variables | Generate HTML with CSS variables from Excel workbook

using System;
using Aspose.Cells;

namespace ActivateCustomCssProperties
{
    // The example creates a workbook, adds sample data and a custom worksheet property, configures HtmlSaveOptions with EnableCssCustomProperties set to true (along with optional settings for CSS separation and base64 image embedding), and saves the workbook as an HTML file that includes CSS custom properties.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data
                worksheet.Cells["A1"].PutValue("Item");
                worksheet.Cells["B1"].PutValue("Description");
                worksheet.Cells["A2"].PutValue("Widget");
                worksheet.Cells["B2"].PutValue("A useful widget");

                // Add a custom property to the worksheet (this will be emitted as a CSS custom property)
                worksheet.CustomProperties.Add("MyCustomProperty", "CustomValue");

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Enable the emission of CSS custom properties (variables) in the generated HTML/CSS
                    EnableCssCustomProperties = true,

                    // Optional: keep the HTML output tidy
                    ExportWorksheetCSSSeparately = false,
                    ExportImagesAsBase64 = true
                };

                // Define output file path
                string outputPath = "WorkbookWithCustomCss.html";

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file successfully saved to '{outputPath}' with CSS custom properties enabled.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred: " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
