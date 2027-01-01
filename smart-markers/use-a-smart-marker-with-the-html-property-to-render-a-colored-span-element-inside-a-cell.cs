// Title: C# example: Using Aspose.Cells &HTML smart marker to render colored <span> text in Excel cells
// Common Searches: how to use &HTML smart marker in Aspose.Cells to display colored text in Excel with C# | Aspose.Cells C# render HTML span with color inside a worksheet using WorkbookDesigner | binding a DataTable to Aspose.Cells smart marker for HTML content rendering | display styled HTML (colored span) in Excel cells using Aspose.Cells smart markers | process &HTML smart marker in C# to generate an Xlsx file with colored text
// Tags: Aspose.Cells smart marker HTML rendering | WorkbookDesigner process HTML content C# | Excel cell colored text via HTML span | DataTable binding to smart marker | Generate styled Excel Xlsx using Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerHtmlDemo
{
    // The sample creates a workbook, places the smart marker "&HTML=MyHtml" in cell A1, builds a DataTable with HTML strings containing colored <span> elements, binds the table to a WorkbookDesigner, processes the smart marker to render the HTML as styled text in the worksheet, and saves the result as an Xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Insert a smart marker that uses the HTML property.
                //    The syntax is: &HTML=ColumnName
                //    When processed, the HTML string from the data source column
                //    will be rendered inside the cell (e.g., colored text).
                // -----------------------------------------------------------------
                // Place the smart marker in cell A1.
                sheet.Cells["A1"].PutValue("&HTML=MyHtml");

                // -----------------------------------------------------------------
                // 3. Prepare the data source.
                //    Create a DataTable with a single column "MyHtml" that holds
                //    HTML strings. Each row will be written to a separate cell
                //    when the smart marker is processed.
                // -----------------------------------------------------------------
                DataTable dt = new DataTable("HtmlData");
                dt.Columns.Add("MyHtml", typeof(string));

                // Row 1: Red colored text
                dt.Rows.Add("<span style='color:red'>Red Text</span>");
                // Row 2: Blue colored text
                dt.Rows.Add("<span style='color:blue'>Blue Text</span>");
                // Row 3: Green colored text with bold
                dt.Rows.Add("<span style='color:green;font-weight:bold'>Green Bold Text</span>");

                // -----------------------------------------------------------------
                // 4. Use WorkbookDesigner to bind the data source and process the
                //    smart marker.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = workbook;
                designer.SetDataSource(dt);
                designer.Process();

                // -----------------------------------------------------------------
                // 5. Save the result.
                // -----------------------------------------------------------------
                string outputPath = "SmartMarkerHtmlResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel to see colored text rendered from HTML.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
