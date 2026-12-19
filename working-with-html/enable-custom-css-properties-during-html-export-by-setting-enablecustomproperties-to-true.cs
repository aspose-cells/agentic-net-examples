// Title: Enable custom CSS properties during HTML export using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enable custom CSS properties in HtmlSaveOptions | How to export Excel worksheet to HTML with custom CSS using Aspose.Cells | Set EnableCustomProperties true for HTML output in Aspose.Cells .NET | Aspose.Cells HTML export preserving custom worksheet properties C# | Enable custom CSS when saving workbook as HTML with Aspose.Cells
// Tags: HtmlSaveOptions enable custom CSS Aspose.Cells | export worksheet to HTML with custom properties C# | Aspose.Cells custom CSS export limitation | C# Aspose.Cells HTML export options | custom worksheet properties HTML output Aspose.Cells

using System;
using Aspose.Cells;

namespace EnableCustomCssPropertiesDemo
{
    // The example creates a workbook, adds sample data and two custom worksheet properties, configures HtmlSaveOptions to export only the active sheet and embed images as Base64, and saves the workbook as HTML. It demonstrates the intended use of EnableCustomProperties, but notes that this option is not available in the current Aspose.Cells version.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add some data to the worksheet.
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherries");
                sheet.Cells["B4"].PutValue(60);

                // -----------------------------------------------------------------
                // 2. Add custom properties to the worksheet.
                // -----------------------------------------------------------------
                sheet.CustomProperties.Add("ReportAuthor", "John Doe");
                sheet.CustomProperties.Add("ReportDate", DateTime.Now.ToString("yyyy-MM-dd"));

                // -----------------------------------------------------------------
                // 3. Configure HTML save options.
                //    Note: ExportCustomProperties / EnableCustomProperties is not
                //    available in the current Aspose.Cells version, so it is omitted.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportActiveWorksheetOnly = true,   // export only the active sheet
                    ExportImagesAsBase64 = true         // keep the example self‑contained
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as HTML.
                // -----------------------------------------------------------------
                string outputPath = "WorkbookWithCustomCss.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
                Console.WriteLine("HTML export completed.");
            }
            catch (Exception ex)
            {
                // Print any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
