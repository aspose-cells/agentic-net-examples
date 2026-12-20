// Title: Generate dynamic row formulas with the Formula parameter in Aspose.Cells smart markers using C#
// Common Searches: C# Aspose.Cells smart marker Formula parameter example for calculating totals | How to insert per‑row Excel formulas with WorkbookDesigner and smart markers | Populate an Excel template with a DataTable and dynamic formulas using Aspose.Cells | Aspose.Cells smart markers formula syntax for multiplying columns in C# | Calculate column totals automatically when processing smart markers in .NET
// Tags: smart marker formula insertion | WorkbookDesigner dynamic formula generation | Aspose.Cells populate Excel with formulas C# | Excel row‑wise calculation using smart markers | C# data table to Excel template with formulas

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkerFormulaDemo
{
    // The example creates a DataTable of products, builds an Excel workbook template with smart markers, and uses the Formula parameter (e.g., &=Formula("=B2*C2")) to insert a row‑specific multiplication formula for the Total column. WorkbookDesigner processes the template, replaces markers with data and relative formulas, recalculates all formulas, saves the workbook, and prints the calculated totals.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare sample data in a DataTable
                // -----------------------------------------------------------------
                DataTable dt = new DataTable("Products");
                dt.Columns.Add("Item", typeof(string));
                dt.Columns.Add("Quantity", typeof(int));
                dt.Columns.Add("Price", typeof(double));

                dt.Rows.Add("Apple", 10, 0.5);
                dt.Rows.Add("Banana", 5, 0.3);
                dt.Rows.Add("Orange", 8, 0.7);
                dt.Rows.Add("Mango", 12, 1.2);

                // -----------------------------------------------------------------
                // 2. Create a workbook template with smart markers.
                //    The Formula parameter is used to generate a dynamic formula
                //    for each row: Total = Quantity * Price
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Template";

                // Header row
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");
                sheet.Cells["D1"].PutValue("Total");

                // Data rows with smart markers
                // & = Item   -> inserts the value of the Item column
                // & = Quantity -> inserts the value of the Quantity column
                // & = Price -> inserts the value of the Price column
                // & = Formula("=B2*C2") -> inserts a formula that multiplies Quantity and Price
                sheet.Cells["A2"].PutValue("&=Item");
                sheet.Cells["B2"].PutValue("&=Quantity");
                sheet.Cells["C2"].PutValue("&=Price");
                sheet.Cells["D2"].PutValue("&=Formula(\"=B2*C2\")");

                // -----------------------------------------------------------------
                // 3. Process smart markers using WorkbookDesigner
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dt);
                designer.Process();

                // After processing, the smart markers are replaced with actual data.
                // The formula placed in column D will be relative to each row.
                // Recalculate all formulas to obtain the results.
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 4. Save the result
                // -----------------------------------------------------------------
                string outputPath = "SmartMarkerFormulaDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Sample of calculated totals:");
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    // Rows are 0‑based in the DataTable but 2‑based in the sheet (header at row 1)
                    int excelRow = i + 1;
                    double total = sheet.Cells[$"D{excelRow}"].DoubleValue;
                    Console.WriteLine($"{sheet.Cells[$"A{excelRow}"].StringValue}: {total}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
