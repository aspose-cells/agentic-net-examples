// Title: Use formula smart markers to calculate row totals and grand total in an Excel workbook with Aspose.Cells for .NET
// Common Searches: aspnet cells smart marker formula per row calculation c# | how to use &=SUM({Data.Column}) placeholder with Aspose.Cells WorkbookDesigner | populate Excel template from DataTable and evaluate formulas using smart markers in C# | dynamic formula evaluation in Aspose.Cells smart markers for totals | add formula parameter to smart marker field for Excel calculations .NET
// Tags: formula smart marker syntax Aspose.Cells | per‑row formula evaluation with WorkbookDesigner | column range placeholder SUM smart marker | binding DataTable to smart marker name | Excel total calculation using smart markers C#

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkerFormulaDemo
{
    // Demonstrates how to embed formula smart markers (e.g., &=B2*C2 and &=SUM({Data.Total})) in an Excel template, bind a DataTable to the WorkbookDesigner, process the markers to populate rows and evaluate per‑row and summary formulas, and save the resulting workbook as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare sample data in a DataTable
                // ------------------------------------------------------------
                DataTable dt = new DataTable("Data");
                dt.Columns.Add("Product", typeof(string));
                dt.Columns.Add("Quantity", typeof(int));
                dt.Columns.Add("Price", typeof(double));

                dt.Rows.Add("Apple", 10, 0.5);
                dt.Rows.Add("Banana", 5, 0.3);
                dt.Rows.Add("Orange", 8, 0.7);
                dt.Rows.Add("Grape", 12, 1.2);

                // ------------------------------------------------------------
                // 2. Create a workbook template with smart markers
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");
                sheet.Cells["D1"].PutValue("Total");

                // Data rows – use smart markers to populate data
                // The smart marker syntax "&=FieldName" tells the designer to put the value.
                // For the Total column we will use a formula smart marker that multiplies
                // Quantity and Price for each row.
                sheet.Cells["A2"].PutValue("&=Data.Product");
                sheet.Cells["B2"].PutValue("&=Data.Quantity");
                sheet.Cells["C2"].PutValue("&=Data.Price");
                // Formula smart marker: the formula is written exactly as an Excel formula,
                // but column references are replaced with smart marker placeholders.
                // Here we calculate Quantity * Price for the current row.
                sheet.Cells["D2"].PutValue("&=B2*C2");

                // The smart marker rows will be repeated for each DataRow in the DataTable.
                // After the data rows we add a summary row that uses a formula smart marker
                // to calculate the grand total of the "Total" column.
                // The placeholder {Data.Total} will be replaced with the column range after population.
                // The syntax for a formula that works on a column range is:
                //   &=SUM({Data.Total})
                // where {Data.Total} expands to the actual cell range (e.g., D2:D5).
                sheet.Cells["C6"].PutValue("Grand Total:");
                sheet.Cells["D6"].PutValue("&=SUM({Data.Total})");

                // ------------------------------------------------------------
                // 3. Configure WorkbookDesigner and bind the data source
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // Bind the DataTable to the smart marker name "Data"
                designer.SetDataSource("Data", dt);

                // ------------------------------------------------------------
                // 4. Process smart markers – this will populate data rows,
                //    evaluate the per‑row formulas, and finally evaluate the
                //    summary formula.
                // ------------------------------------------------------------
                designer.Process();

                // ------------------------------------------------------------
                // 5. Save the result
                // ------------------------------------------------------------
                string outputPath = "SmartMarkerFormulaResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
