// Title: How to insert detail smart markers on a separate worksheet using the DetailSheet parameter with Aspose.Cells for C#
// Common Searches: C# Aspose.Cells detail smart markers on a different sheet | set DetailSheet property for master‑detail smart markers in Aspose.Cells | populate Excel workbook with master‑detail DataSet using smart markers C# | Aspose.Cells example of using WorkbookDesigner with a separate detail sheet | link master and detail tables to smart markers in C#
// Tags: Aspose.Cells WorkbookDesigner detail smart markers | C# master‑detail smart markers Excel | DetailSheet parameter Aspose.Cells | populate separate worksheet with smart markers | DataSet relation smart markers Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerDetailExample
{
    // The example creates a workbook template with a Master sheet containing a master smart marker and a Detail sheet containing detail smart markers. It builds a DataSet with Orders and OrdersDetails tables linked by a DataRelation, assigns the DataSet to a WorkbookDesigner, processes the smart markers (using the DetailSheet parameter to target the Detail worksheet), and saves the populated workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook template with master and detail smart markers
                // -----------------------------------------------------------------
                Workbook templateWorkbook = new Workbook();

                // ----- Master sheet -----
                Worksheet masterSheet = templateWorkbook.Worksheets[0];
                masterSheet.Name = "Master";

                // Header
                masterSheet.Cells["A1"].PutValue("Order ID");
                // Master smart marker (will be replaced with each OrderID)
                masterSheet.Cells["A2"].PutValue("&=Orders.OrderID");

                // ----- Detail sheet -----
                Worksheet detailSheet = templateWorkbook.Worksheets.Add("Detail");

                // Headers for detail data
                detailSheet.Cells["A1"].PutValue("Product");
                detailSheet.Cells["B1"].PutValue("Quantity");

                // Detail smart markers (will be repeated for each master row)
                detailSheet.Cells["A2"].PutValue("&=OrdersDetails.ProductName");
                detailSheet.Cells["B2"].PutValue("&=OrdersDetails.Quantity");

                // -----------------------------------------------------------------
                // 2. Build the data source (DataSet with master‑detail relationship)
                // -----------------------------------------------------------------
                DataSet dataSet = new DataSet();

                // Master table: Orders
                DataTable ordersTable = new DataTable("Orders");
                ordersTable.Columns.Add("OrderID", typeof(int));
                ordersTable.Rows.Add(1);
                ordersTable.Rows.Add(2);
                dataSet.Tables.Add(ordersTable);

                // Detail table: OrdersDetails
                DataTable detailsTable = new DataTable("OrdersDetails");
                detailsTable.Columns.Add("OrderID", typeof(int));
                detailsTable.Columns.Add("ProductName", typeof(string));
                detailsTable.Columns.Add("Quantity", typeof(int));

                // Detail rows linked to OrderID 1
                detailsTable.Rows.Add(1, "Apple", 10);
                detailsTable.Rows.Add(1, "Banana", 5);

                // Detail rows linked to OrderID 2
                detailsTable.Rows.Add(2, "Orange", 7);
                detailsTable.Rows.Add(2, "Grape", 3);

                dataSet.Tables.Add(detailsTable);

                // Define the relation between master and detail tables
                DataRelation relation = new DataRelation(
                    "Orders_Details",
                    ordersTable.Columns["OrderID"]!,
                    detailsTable.Columns["OrderID"]!);
                dataSet.Relations.Add(relation);

                // -----------------------------------------------------------------
                // 3. Process smart markers (detail markers are on the "Detail" sheet)
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
                designer.SetDataSource(dataSet);
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the resulting workbook
                // -----------------------------------------------------------------
                string outputPath = "SmartMarkerDetailResult.xlsx";
                templateWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing smart markers:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
