// Title: How to use a master smart marker in Aspose.Cells C# to repeat a template row for each DataTable record
// Common Searches: Aspose.Cells C# master smart marker repeat rows for each DataTable row | C# example of using &=Data smart marker to duplicate Excel rows | How to bind a DataTable to WorkbookDesigner and process master smart markers | Create Excel template with master smart marker in Aspose.Cells C# | Expand template rows using master smart markers in Aspose.Cells
// Tags: master smart marker row expansion | WorkbookDesigner data source binding C# | DataTable smart marker integration Aspose.Cells | Excel row duplication via smart markers | template row repetition Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerMasterExample
{
    // The example builds a DataTable named "Data" with product details, creates an in‑memory Excel template where the first cell of a row contains the master smart marker "&=Data" and subsequent cells reference its fields, binds the DataTable to a WorkbookDesigner, processes the smart markers to automatically duplicate the row for each record, and saves the resulting workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare the master data source (DataTable) with sample data
                // ------------------------------------------------------------
                DataTable masterTable = new DataTable("Data"); // The name "Data" will be used in smart markers
                masterTable.Columns.Add("Name", typeof(string));
                masterTable.Columns.Add("Quantity", typeof(int));
                masterTable.Columns.Add("Price", typeof(double));

                masterTable.Rows.Add("Apple", 10, 0.5);
                masterTable.Rows.Add("Banana", 20, 0.3);
                masterTable.Rows.Add("Orange", 15, 0.4);
                masterTable.Rows.Add("Grapes", 12, 0.8);

                // ------------------------------------------------------------
                // 2. Create a workbook that will serve as the template
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Template";

                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                // Row that contains the master smart marker.
                // The master marker "&=Data" placed in the first cell tells Aspose.Cells
                // to repeat this entire row for each record in the "Data" table.
                sheet.Cells["A2"].PutValue("&=Data");
                sheet.Cells["B2"].PutValue("&=Data.Quantity");
                sheet.Cells["C2"].PutValue("&=Data.Price");

                // ------------------------------------------------------------
                // 3. Bind the data source to the workbook designer and process
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // The DataTable's TableName ("Data") matches the smart marker name.
                designer.SetDataSource(masterTable);
                designer.Process(); // This expands the master row for each record.

                // ------------------------------------------------------------
                // 4. Save the resulting workbook
                // ------------------------------------------------------------
                string outputPath = "MasterSmartMarkerResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
