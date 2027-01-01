// Title: Export an Aspose.Cells workbook to HTML while omitting document, workbook, and worksheet properties in C#
// Common Searches: Aspose.Cells C# export workbook to HTML without metadata | How to hide document properties when saving Excel as HTML using Aspose | C# convert Excel to HTML and exclude workbook and worksheet properties with Aspose.Cells | Remove custom properties from HTML output in Aspose.Cells C# | Save Excel file as HTML without meta tags using Aspose.Cells library
// Tags: HtmlSaveOptions ExportDocumentProperties false | HtmlSaveOptions ExportWorkbookProperties false | HtmlSaveOptions ExportWorksheetProperties false | Aspose.Cells suppress HTML metadata | C# Aspose.Cells HTML conversion without properties

using System;
using Aspose.Cells;

// The example creates a workbook, adds data and various document, custom, and worksheet properties, then configures HtmlSaveOptions with ExportDocumentProperties, ExportWorkbookProperties, and ExportWorksheetProperties set to false, and finally saves the workbook as an HTML file that contains no metadata.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a sample workbook and populate it with data.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleSheet";

            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(2.99);
            sheet.Cells["A3"].PutValue("Orange");
            sheet.Cells["B3"].PutValue(1.79);
            sheet.Cells["A4"].PutValue("Total:");
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // ------------------------------------------------------------
            // 2. Add some document, workbook and worksheet properties.
            //    These will be omitted from the generated HTML.
            // ------------------------------------------------------------
            workbook.BuiltInDocumentProperties.Title = "Demo Workbook";
            workbook.BuiltInDocumentProperties.Author = "John Doe";
            workbook.CustomDocumentProperties.Add("CustomProp", "CustomValue");

            // Worksheet‑level custom properties are stored in the worksheet's
            // CustomProperties collection.
            sheet.CustomProperties.Add("SheetProp", "SheetValue");

            // ------------------------------------------------------------
            // 3. Configure HtmlSaveOptions to suppress all property export.
            // ------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Do not export document (meta) properties.
                ExportDocumentProperties = false,

                // Do not export workbook‑level properties.
                ExportWorkbookProperties = false,

                // Do not export worksheet‑level properties.
                ExportWorksheetProperties = false
            };

            // ------------------------------------------------------------
            // 4. Save the workbook as HTML.
            // ------------------------------------------------------------
            string outputHtml = "WorkbookWithoutProperties.html";
            workbook.Save(outputHtml, htmlOptions);

            Console.WriteLine($"Workbook successfully exported to HTML without any properties: {outputHtml}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
