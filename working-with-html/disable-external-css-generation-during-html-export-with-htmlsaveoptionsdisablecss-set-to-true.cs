// Title: Disable external CSS when exporting Excel to HTML with Aspose.Cells HtmlSaveOptions in C#
// Common Searches: Aspose.Cells C# export workbook to HTML without generating a CSS file | How to use HtmlSaveOptions.DisableCss to suppress CSS in HTML output | Example of disabling external stylesheet when saving Excel as HTML with Aspose.Cells | C# code to export Excel to HTML with no external CSS using Aspose.Cells | Turn off CSS generation in Aspose.Cells HTML export options
// Tags: HtmlSaveOptions.DisableCss property | Aspose.Cells HTML export without external stylesheet | C# Excel to HTML conversion settings | prevent external CSS file Aspose.Cells | disable stylesheet generation Aspose.Cells HTML save

using System;
using Aspose.Cells;

// The sample creates a workbook, fills it with data, configures HtmlSaveOptions.DisableCss = true to stop Aspose.Cells from creating an external CSS file, and saves the workbook as an HTML document while handling any errors.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and populate it with some sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(85);
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(60);

            // -----------------------------------------------------------------
            // 2. Configure HTML save options.
            //    Setting DisableCss to true prevents Aspose.Cells from generating
            //    an external CSS file (or <style> block) during the HTML export.
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // The property name is taken directly from the task description.
                // If the library version you are using uses a different name
                // (e.g., ExportCss), replace it accordingly.
                DisableCss = true
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook as HTML using the configured options.
            // -----------------------------------------------------------------
            string outputFile = "SampleOutput.html";
            workbook.Save(outputFile, htmlOptions);

            Console.WriteLine($"Workbook successfully saved to '{outputFile}' with external CSS disabled.");
        }
        catch (Exception ex)
        {
            // -----------------------------------------------------------------
            // 4. Report any errors that occur during processing.
            // -----------------------------------------------------------------
            Console.WriteLine("An error occurred while exporting the workbook to HTML:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
