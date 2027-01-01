// Title: Generate HTML from an Excel workbook with locale‑aware date formatting using Aspose.Cells for .NET
// Common Searches: how to export an Excel workbook to HTML with culture specific date format using Aspose.Cells in C# | set workbook CultureInfo for HTML output Aspose.Cells .NET | Aspose.Cells HTML export preserve date formatting based on locale | C# export Excel dates to HTML using en-GB culture with Aspose.Cells | configure HtmlSaveOptions to keep grid lines and locale‑aware dates
// Tags: Aspose.Cells HtmlSaveOptions culture settings | Workbook.Settings.CultureInfo for HTML conversion | locale based date rendering in HTML export | C# short date style number 14 Aspose.Cells | grid lines export in Aspose.Cells HTML output

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsHtmlExport
{
    // The example loads or creates a workbook, applies a built‑in short date style, sets the workbook's CultureInfo (e.g., en-GB) to control locale‑aware formatting, configures HtmlSaveOptions (including grid line export), and saves the workbook as HTML so that date values appear according to the specified regional settings.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input and output files.
            // Adjust these paths as needed for your environment.
            string inputFilePath = "input.xlsx";
            string outputHtmlPath = "output.html";

            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook.
                //    If the input file does not exist we create a simple workbook
                //    with a few date values to demonstrate locale‑aware formatting.
                // -----------------------------------------------------------------
                Workbook workbook;

                if (File.Exists(inputFilePath))
                {
                    workbook = new Workbook(inputFilePath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate some sample data.
                    cells["A1"].PutValue("Date (US)");
                    cells["B1"].PutValue(DateTime.Now);

                    cells["A2"].PutValue("Date (UK)");
                    cells["B2"].PutValue(DateTime.Now.AddDays(-1));

                    // Apply a built‑in short date format (Number = 14) to the date cells.
                    Style dateStyle = workbook.CreateStyle();
                    dateStyle.Number = 14; // Built‑in short date format.
                    cells["B1"].SetStyle(dateStyle);
                    cells["B2"].SetStyle(dateStyle);
                }

                // -----------------------------------------------------------------
                // 2. Set the workbook's locale (culture) that will be used when
                //    converting values to strings (including dates) for HTML.
                // -----------------------------------------------------------------
                // Example: British English (dd/MM/yyyy) – change as required.
                workbook.Settings.CultureInfo = new CultureInfo("en-GB");

                // -----------------------------------------------------------------
                // 3. Configure HTML save options.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export grid lines for better visual fidelity.
                    ExportGridLines = true
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as HTML.
                // -----------------------------------------------------------------
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"HTML file successfully generated at: {Path.GetFullPath(outputHtmlPath)}");
                Console.WriteLine($"Workbook locale used: {workbook.Settings.CultureInfo.Name}");
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – no failures are hidden.
                Console.Error.WriteLine("An error occurred while generating HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
