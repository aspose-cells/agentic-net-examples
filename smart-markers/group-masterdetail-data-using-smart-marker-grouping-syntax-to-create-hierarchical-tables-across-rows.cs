// Title: Generate hierarchical master‑detail Excel report using Aspose.Cells smart marker grouping syntax in C#
// Common Searches: aspnet c# generate master detail Excel report using Aspose.Cells smart marker grouping | how to use &<# syntax to start a group in Aspose.Cells smart markers | create hierarchical customers and orders sheet with Aspose.Cells WorkbookDesigner | C# example of processing DataSet with relations in Aspose.Cells template | format date and amount columns in Aspose.Cells smart marker generated Excel
// Tags: group rows with &<# marker Aspose.Cells | hierarchical Excel report generation Aspose.Cells | WorkbookDesigner set data source DataSet C# | apply date style mm-dd-yyyy Aspose.Cells | apply currency format $#,##0.00 Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

// The sample creates a DataSet with Customers and Orders tables linked by a DataRelation, builds a template workbook that uses smart marker grouping syntax (including the '&' start marker) to produce hierarchical master‑detail rows, applies date and currency formatting, processes the template with WorkbookDesigner, and saves the resulting Excel file.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Prepare master‑detail data in a DataSet
            DataSet ds = new DataSet();

            // Master table: Customers
            DataTable dtCustomers = new DataTable("Customers");
            dtCustomers.Columns.Add("CustomerID", typeof(int));
            dtCustomers.Columns.Add("CustomerName", typeof(string));

            dtCustomers.Rows.Add(1, "Alpha Corp");
            dtCustomers.Rows.Add(2, "Beta Ltd");
            dtCustomers.Rows.Add(3, "Gamma Inc");

            // Detail table: Orders
            DataTable dtOrders = new DataTable("Orders");
            dtOrders.Columns.Add("OrderID", typeof(int));
            dtOrders.Columns.Add("CustomerID", typeof(int));
            dtOrders.Columns.Add("OrderDate", typeof(DateTime));
            dtOrders.Columns.Add("Amount", typeof(double));

            dtOrders.Rows.Add(101, 1, new DateTime(2023, 1, 15), 1250.00);
            dtOrders.Rows.Add(102, 1, new DateTime(2023, 2, 20), 980.50);
            dtOrders.Rows.Add(201, 2, new DateTime(2023, 3, 5), 430.75);
            dtOrders.Rows.Add(202, 2, new DateTime(2023, 3, 18), 210.00);
            dtOrders.Rows.Add(301, 3, new DateTime(2023, 4, 2), 1500.00);

            ds.Tables.Add(dtCustomers);
            ds.Tables.Add(dtOrders);

            // Define relation so that Aspose.Cells can navigate from master to detail
            DataRelation rel = new DataRelation(
                "CustOrders",
                dtCustomers.Columns["CustomerID"],
                dtOrders.Columns["CustomerID"]);
            ds.Relations.Add(rel);

            // 2. Build a template workbook with smart markers and grouping syntax
            Workbook template = new Workbook();
            Worksheet ws = template.Worksheets[0];
            Cells cells = ws.Cells;

            // Header for master data
            cells["A1"].PutValue("Customer ID");
            cells["B1"].PutValue("Customer Name");

            // Master row – start of group (note the leading '&' before the opening tag)
            cells["A2"].PutValue("&<#=Customers.CustomerID#>");
            cells["B2"].PutValue("<#=Customers.CustomerName#>");

            // Header for detail data (will be repeated for each master)
            cells["A3"].PutValue("Order ID");
            cells["B3"].PutValue("Order Date");
            cells["C3"].PutValue("Amount");

            // Detail row – will be repeated for each order belonging to the current customer
            cells["A4"].PutValue("<#=Orders.OrderID#>");
            cells["B4"].PutValue("<#=Orders.OrderDate#>");
            cells["C4"].PutValue("<#=Orders.Amount#>");

            // End of group marker (no ampersand)
            cells["A5"].PutValue("<#=Customers.CustomerID#>");

            // Optional: format the date and amount columns
            Style dateStyle = template.CreateStyle();
            dateStyle.Custom = "mm-dd-yyyy";
            Style amountStyle = template.CreateStyle();
            amountStyle.Custom = "$#,##0.00";

            cells["B4"].SetStyle(dateStyle);
            cells["C4"].SetStyle(amountStyle);

            // Auto‑fit columns for better appearance
            ws.AutoFitColumns();

            // 3. Process the template with the data source
            WorkbookDesigner designer = new WorkbookDesigner(template);
            designer.SetDataSource(ds);
            designer.Process();

            // 4. Save the result
            string outputPath = "MasterDetailSmartMarkerOutput.xlsx";
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook generated successfully: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
