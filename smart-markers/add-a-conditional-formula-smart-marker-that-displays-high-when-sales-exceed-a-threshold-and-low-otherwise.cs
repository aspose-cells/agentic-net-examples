// Title: Create a conditional IF smart marker in Aspose.Cells for .NET to label sales as High or Low
// Common Searches: how to add an IF smart marker in Aspose.Cells C# to show High or Low | Aspose.Cells conditional smart marker based on DataTable column value | C# generate Excel report with smart marker that evaluates an IF formula | using WorkbookDesigner to apply conditional formulas with smart markers in .NET | example of sales threshold labeling using Aspose.Cells smart markers
// Tags: Aspose.Cells IF smart marker formula | WorkbookDesigner data binding with DataTable | C# generate Excel using smart markers | sales performance labeling with smart markers | conditional formula evaluation in Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerConditionalFormulaDemo
{
    // The example creates a workbook, builds a DataTable with sales figures, inserts a simple smart marker for the sales column and a conditional IF smart marker that returns "High" when the sales value exceeds 1000 and "Low" otherwise, binds the DataTable to the WorkbookDesigner, processes the smart markers to populate data and evaluate the formula, and saves the resulting Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook that will hold both data and the template.
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare the data source (DataTable) with sales values.
                // -------------------------------------------------
                DataTable salesTable = new DataTable("SalesData");
                salesTable.Columns.Add("Sales", typeof(double));

                // Sample sales data
                salesTable.Rows.Add(750);
                salesTable.Rows.Add(1250);
                salesTable.Rows.Add(500);
                salesTable.Rows.Add(2000);
                salesTable.Rows.Add(950);

                // -------------------------------------------------
                // 2. Add a worksheet that will serve as the template.
                // -------------------------------------------------
                Worksheet templateSheet = workbook.Worksheets[0];
                templateSheet.Name = "Report";

                // Add headers
                templateSheet.Cells["A1"].PutValue("Sales");
                templateSheet.Cells["B1"].PutValue("Performance");

                // Insert smart marker for sales value (simple data binding)
                templateSheet.Cells["A2"].PutValue("&=Sales");

                // Insert conditional formula smart marker.
                // Returns "High" if Sales > 1000, otherwise "Low".
                templateSheet.Cells["B2"].PutValue("&=IF(Sales>1000,\"High\",\"Low\")");

                // -------------------------------------------------
                // 3. Configure the WorkbookDesigner.
                // -------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // Bind the DataTable to the smart markers.
                designer.SetDataSource(salesTable);

                // Process the smart markers – this will populate the data and evaluate the conditional formula.
                designer.Process();

                // -------------------------------------------------
                // 4. Save the resulting workbook.
                // -------------------------------------------------
                string outputPath = "ConditionalSmartMarkerResult.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
