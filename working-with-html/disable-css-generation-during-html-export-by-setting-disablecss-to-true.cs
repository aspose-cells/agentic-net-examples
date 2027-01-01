// Title: Disable CSS generation while exporting an Excel workbook to HTML with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export workbook to HTML without creating CSS file | How to turn off CSS output in HtmlSaveOptions when saving Excel as HTML | Set DisableCss property true in Aspose.Cells HTML export example | C# code to generate HTML from Excel using Aspose.Cells with no CSS | Prevent Aspose.Cells from embedding style sheets in HTML output | Aspose.Cells HtmlSaveOptions DisableCss usage sample | Export Excel to plain HTML using Aspose.Cells .NET without CSS
// Tags: Aspose.Cells HtmlSaveOptions DisableCss | export Excel to HTML without CSS Aspose.Cells | C# Aspose.Cells HTML export options | disable stylesheet generation Aspose.Cells | HTML save options for Excel workbook .NET | Aspose.Cells HTML output styling control

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example loads or creates an Excel workbook, applies a simple style, configures HtmlSaveOptions with DisableCss set to true, and saves the workbook as an HTML file. This suppresses the generation of any CSS sections or external style sheets, producing plain HTML output.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths (adjust as needed)
            string inputFile = "sample.xlsx";
            string outputFile = "sample_no_css.html";

            // Ensure we have a workbook to work with.
            // If the input file does not exist, create a simple workbook on the fly.
            Workbook workbook;
            if (System.IO.File.Exists(inputFile))
            {
                workbook = new Workbook(inputFile);
                Console.WriteLine($"Loaded workbook from \"{inputFile}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Widget");
                cells["B2"].PutValue(29.99);
                cells["A3"].PutValue("Gadget");
                cells["B3"].PutValue(49.95);
                cells["A4"].PutValue("Doohickey");
                cells["B4"].PutValue(15.75);

                // Apply a simple style to demonstrate that CSS would normally be generated
                Style style = workbook.CreateStyle();
                style.Font.Color = System.Drawing.Color.Blue;
                style.Font.IsBold = true;
                cells["A1"].SetStyle(style);
                cells["B1"].SetStyle(style);

                Console.WriteLine("Created a new workbook with sample data.");
            }

            // Configure HTML save options to disable CSS generation
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
            htmlOptions.DisableCss = true; // This disables the creation of a separate CSS file/section

            // Optional: you can also control other aspects, e.g., embed images as Base64
            // htmlOptions.ExportImagesAsBase64 = true;

            try
            {
                // Save the workbook as HTML with the configured options
                workbook.Save(outputFile, htmlOptions);
                Console.WriteLine($"Workbook successfully saved to \"{outputFile}\" with CSS disabled.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during HTML export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
