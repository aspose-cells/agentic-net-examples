using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace AsposeCellsHtmlExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define output HTML file name
            string outputHtml = "ExportedWorkbook.html";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(2.50);

                // Apply a thick border to the header row
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thick;
                headerStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thick;
                headerStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thick;
                headerStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thick;
                headerStyle.Borders[BorderType.TopBorder].Color = Color.Black;
                headerStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
                headerStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
                headerStyle.Borders[BorderType.RightBorder].Color = Color.Black;

                // Apply the style to header cells
                sheet.Cells["A1"].SetStyle(headerStyle);
                sheet.Cells["B1"].SetStyle(headerStyle);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export grid lines to make the HTML easier to view
                    ExportGridLines = true,

                    // Set a page title
                    PageTitle = "Sample Workbook Export"
                };

                // Save the workbook as HTML
                workbook.Save(outputHtml, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to HTML file: {Path.GetFullPath(outputHtml)}");
                Console.WriteLine("ExportGridLines was set to true to improve visibility of the HTML output.");
            }
            catch (Exception ex)
            {
                // Output detailed error information
                Console.Error.WriteLine("An error occurred during the HTML export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.ExitCode = 1;
            }
        }
    }
}