// Title: Export a defined print area to HTML without workbook properties using Aspose.Cells for .NET
// Common Searches: c# aspocells export only the print area to html | how to hide workbook metadata when saving as html with aspocells | aspocells htmlsaveoptions exportprintareaonly true example | save selected range as html using aspocells c# | remove document properties from html output in aspocells
// Tags: htmlsaveoptions exportprintareaonly c# | aspocells html export without document properties | print area only html export aspocells | exclude workbook metadata html aspocells | configure htmlsaveoptions for print area aspocells | aspocells save worksheet as html print range

using System;
using Aspose.Cells;

namespace ExportPrintAreaWithoutDocumentProperties
{
    // The example creates a workbook, populates it with sample data, defines a print area (A1:C3), and uses HtmlSaveOptions with ExportPrintAreaOnly set to true and ExportDocumentProperties set to false to generate an HTML file that contains only the specified print area and omits all workbook metadata.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define file paths
                string workbookPath = "SampleWorkbook.xlsx";
                string htmlOutputPath = "PrintAreaOnly.html";

                // -----------------------------------------------------------------
                // 1. Create a workbook (or load an existing one) and set up data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue(0.5);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["C3"].PutValue(0.3);

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(15);
                sheet.Cells["C4"].PutValue(0.8);

                // -----------------------------------------------------------------
                // 2. Define a print area (e.g., only the first three rows)
                // -----------------------------------------------------------------
                // Print area is defined using the PageSetup.PrintArea property.
                // The area is expressed in A1 style notation.
                sheet.PageSetup.PrintArea = "A1:C3";

                // -----------------------------------------------------------------
                // 3. Configure HTML save options:
                //    - ExportPrintAreaOnly = true  => only the defined print area is exported.
                //    - ExportDocumentProperties = false => document properties are omitted.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportPrintAreaOnly = true,
                    ExportDocumentProperties = false,
                    // Optional: make the HTML more readable
                    ExportGridLines = true,
                    ExportHeadings = true
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook to HTML using the configured options
                // -----------------------------------------------------------------
                workbook.Save(htmlOutputPath, htmlOptions);

                Console.WriteLine($"HTML file successfully created at '{htmlOutputPath}'.");
                Console.WriteLine("Only the defined print area was exported, and document properties were omitted.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
