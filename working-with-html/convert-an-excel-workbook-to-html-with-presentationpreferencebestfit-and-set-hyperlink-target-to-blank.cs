// Title: Convert an Excel workbook to HTML with BestFit layout and blank hyperlink target using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML with BestFit presentation | How to set hyperlink target to _blank when saving Excel as HTML with Aspose.Cells | Using HtmlSaveOptions PresentationPreference in Aspose.Cells .NET example | C# convert .xlsx to .html preserving hyperlinks with Aspose.Cells | BestFit layout HTML export from Excel using Aspose.Cells C#
// Tags: Aspose.Cells HtmlSaveOptions PresentationPreference | Excel to HTML conversion Aspose.Cells | BestFit layout Aspose.Cells HTML export | hyperlink target blank Aspose.Cells HTML | C# workbook.Save HTML Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlConversion
{
    // The sample loads an existing Excel file or creates a new workbook with a hyperlink, configures HtmlSaveOptions with PresentationPreference enabled for a BestFit layout, and saves the workbook as HTML. The code notes that the ExportHyperlinkTarget property is not available in this version, so hyperlinks retain their default behavior rather than opening in a new window.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.html";

            Workbook workbook = null;

            try
            {
                if (File.Exists(inputFile))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputFile);
                    Console.WriteLine($"Loaded workbook from \"{inputFile}\".");
                }
                else
                {
                    // Create a new workbook with sample data and a hyperlink
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Sample";

                    sheet.Cells["A1"].PutValue("Aspose.Cells HTML Conversion Demo");
                    sheet.Cells["A3"].PutValue("Click the link below:");
                    sheet.Cells["A4"].PutValue("Aspose.Cells Home Page");

                    // Add a hyperlink to cell A4 (row 3, column 0)
                    sheet.Hyperlinks.Add(3, 0, 1, 1, "https://www.aspose.com/cells");
                    Console.WriteLine("Created a new workbook with sample data and a hyperlink.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error loading or creating workbook:");
                Console.WriteLine(ex.Message);
                return;
            }

            // Configure HTML save options:
            // PresentationPreference = true enables the BestFit presentation style.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                PresentationPreference = true
                // ExportHyperlinkTarget is not available in this version;
                // hyperlinks will be rendered with their default behavior.
            };

            // Save the workbook as HTML using the configured options.
            try
            {
                workbook.Save(outputFile, htmlOptions);
                Console.WriteLine($"Workbook successfully saved as HTML to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during HTML conversion:");
                Console.WriteLine(ex.Message);
            }

            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
