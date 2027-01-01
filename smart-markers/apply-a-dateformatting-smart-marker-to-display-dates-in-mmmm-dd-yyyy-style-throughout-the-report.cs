// Title: How to apply a "MMMM dd, yyyy" date format using smart markers in Aspose.Cells with C#
// Common Searches: C# Aspose.Cells smart marker format date as January 05, 2023 | Apply custom date format MMMM dd, yyyy in Excel report using WorkbookDesigner | Bind a DataTable to WorkbookDesigner and format dates with smart markers in C# | Generate an Excel file with formatted order dates via smart markers | Aspose.Cells example for date smart marker formatting with DataTable source
// Tags: smart marker date formatting Aspose.Cells | WorkbookDesigner data source binding C# | custom date format MMMM dd yyyy Excel | generate Excel report with smart markers | Aspose.Cells C# date smart marker example

using System;
using System.Data;
using Aspose.Cells;

// The sample creates a template workbook, inserts a smart marker "&=Orders.OrderDate:MMMM dd, yyyy" to format dates, builds a DataTable named "Orders" with DateTime values, binds the table to a WorkbookDesigner, processes the markers, and saves the formatted report as Report.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a template workbook with a smart marker that includes
            //    a date format string "MMMM dd, yyyy".
            // ------------------------------------------------------------
            Workbook templateWorkbook = new Workbook();
            Worksheet sheet = templateWorkbook.Worksheets[0];
            sheet.Name = "Report";

            // Header
            sheet.Cells["A1"].PutValue("Order Date");

            // Smart marker with date format.
            // The syntax "&=DataSource.ColumnName:FormatString" tells Aspose.Cells
            // to replace the marker with the column value and apply the given format.
            // Here we use "MMMM dd, yyyy" to get e.g. "January 05, 2023".
            sheet.Cells["A2"].PutValue("&=Orders.OrderDate:MMMM dd, yyyy");

            // ------------------------------------------------------------
            // 2. Prepare the data source – a DataTable with a DateTime column.
            // ------------------------------------------------------------
            DataTable ordersTable = new DataTable("Orders");
            ordersTable.Columns.Add("OrderDate", typeof(DateTime));

            // Sample dates
            ordersTable.Rows.Add(new DateTime(2023, 1, 5));
            ordersTable.Rows.Add(new DateTime(2023, 2, 14));
            ordersTable.Rows.Add(new DateTime(2023, 3, 31));
            ordersTable.Rows.Add(new DateTime(2023, 12, 25));

            // ------------------------------------------------------------
            // 3. Use WorkbookDesigner to process the smart markers.
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
            // Bind the DataTable to the designer. The table name ("Orders") must match
            // the name used in the smart marker.
            designer.SetDataSource(ordersTable);
            designer.Process();

            // ------------------------------------------------------------
            // 4. Save the resulting report.
            // ------------------------------------------------------------
            string outputPath = "Report.xlsx";
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Report generated successfully: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
