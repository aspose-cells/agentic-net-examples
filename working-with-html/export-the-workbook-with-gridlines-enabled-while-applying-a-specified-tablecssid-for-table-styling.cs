// Title: Export an Aspose.Cells workbook to HTML with visible gridlines and a custom TableCssId using C#
// Common Searches: Aspose.Cells C# export workbook to HTML with gridlines enabled | set TableCssId for HTML table when saving workbook with Aspose.Cells | how to show worksheet gridlines in HTML output using Aspose.Cells | C# HtmlSaveOptions PresentationPreference and custom CSS ID example | add ListObject table and export to HTML with custom styling Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions TableCssId | export workbook to HTML with gridlines Aspose.Cells | C# ListObject table styling in HTML output | PresentationPreference HTML export Aspose.Cells | enable worksheet gridlines for HTML export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ExportWorkbookWithGridlinesAndTableCss
{
    // The example creates a workbook, fills it with sample data, adds a ListObject table, enables worksheet gridlines, configures HtmlSaveOptions with a custom TableCssId and PresentationPreference, and saves the workbook as an HTML file where gridlines are visible and the table can be styled via the specified CSS ID.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output HTML file
                string outputHtmlPath = "ExportedWorkbook.html";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and access the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate sample data
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue(85);

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["C3"].PutValue(92);

                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Charlie");
                sheet.Cells["C4"].PutValue(78);

                // Define the range that will become a table (ListObject)
                int firstRow = 0;       // zero‑based index (row 1)
                int firstColumn = 0;    // column A
                int totalRows = 4;      // header + 3 data rows
                int totalColumns = 3;   // ID, Name, Score

                // Add a ListObject (table) to the worksheet
                int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                ListObject table = sheet.ListObjects[tableIndex];

                // Set table properties (Name property may not be available in older versions)
                // table.Name = "SampleTable"; // Uncomment if supported
                table.ShowHeaderRow = true;
                table.ShowTotals = false; // Use ShowTotals instead of ShowTotalRow

                // Enable gridlines for the worksheet (visible when exported to HTML)
                sheet.IsGridlinesVisible = true;

                // Prepare HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    TableCssId = "customTableStyle",   // custom CSS ID for tables
                    PresentationPreference = true      // more presentation‑oriented HTML
                };

                // Save the workbook as HTML with the specified options
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to '{outputHtmlPath}'.");
                Console.WriteLine("Gridlines are enabled and the table uses CSS ID: " + htmlOptions.TableCssId);
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
