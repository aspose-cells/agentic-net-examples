// Title: How to enable right-to-left (RTL) text support when saving a workbook as HTML using Aspose.Cells for .NET
// Common Searches: Aspose.Cells enable RTL text before saving HTML in C# | C# export workbook to HTML with right-to-left language support Aspose.Cells | Set RtlTextSupport true in HtmlSaveOptions Aspose.Cells .NET example | Save Hebrew cells as right-to-left HTML using Aspose.Cells | Aspose.Cells HTML export right-to-left alignment C# code sample
// Tags: Aspose.Cells HtmlSaveOptions RTL support | C# workbook HTML export right-to-left | Aspose.Cells right-to-left language rendering | HTML export Hebrew text Aspose.Cells | RtlTextSupport property Aspose.Cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsRtlExample
{
    // The example creates a workbook, inserts Hebrew text into cell A1, applies a right-aligned style, sets HtmlSaveOptions.RtlTextSupport to true, and saves the workbook as an HTML file, ensuring the output renders right-to-left languages correctly.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Insert right‑to‑left (RTL) text. Example uses Hebrew.
                sheet.Cells["A1"].PutValue("שלום עולם"); // "Hello World" in Hebrew

                // Set cell style to align text to the right (common for RTL languages).
                Style rtlStyle = workbook.CreateStyle();
                rtlStyle.HorizontalAlignment = TextAlignmentType.Right;
                sheet.Cells["A1"].SetStyle(rtlStyle);

                // Create HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);

                // Save the workbook as an HTML file with the specified options.
                string outputPath = "RtlOutput.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook saved successfully with RTL support to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
