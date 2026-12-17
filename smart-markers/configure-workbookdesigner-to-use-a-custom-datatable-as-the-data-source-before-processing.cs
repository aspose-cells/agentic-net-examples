// Title: How to bind a custom DataTable to WorkbookDesigner for smart marker processing in C# using Aspose.Cells
// Common Searches: Aspose.Cells C# set DataTable as data source for WorkbookDesigner smart markers | example of WorkbookDesigner.SetDataSource with a DataTable in C# | populate Excel smart markers from a DataTable using Aspose.Cells | bind a DataTable named MyTable to smart markers in an Aspose.Cells workbook | process smart markers after assigning a custom DataTable in C# Aspose.Cells
// Tags: WorkbookDesigner data source assignment using DataTable | Aspose.Cells smart markers using DataTable | C# Excel generation from DataTable via WorkbookDesigner | custom data source for Aspose.Cells smart markers | process smart markers after data binding in C#

using System;
using System.Data;
using Aspose.Cells;

namespace WorkbookDesignerDataTableDemo
{
    // The example creates a DataTable called "MyTable" with Name and Quantity columns, fills it with sample rows, builds a new workbook containing smart marker cells that reference the table, configures a WorkbookDesigner instance, assigns the DataTable as the data source via SetDataSource, processes the smart markers to populate the worksheet, and saves the result as Output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a DataTable that will serve as the custom data source.
                DataTable dataTable = new DataTable("MyTable");
                dataTable.Columns.Add("Name", typeof(string));
                dataTable.Columns.Add("Quantity", typeof(int));

                // Populate the DataTable with sample data.
                dataTable.Rows.Add("Apple", 120);
                dataTable.Rows.Add("Banana", 85);
                dataTable.Rows.Add("Orange", 60);

                // 2. Create a new workbook and add smart markers that reference the DataTable.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");

                // Smart marker rows – the markers will be replaced with data from the DataTable.
                sheet.Cells["A2"].PutValue("&=MyTable.Name");
                sheet.Cells["B2"].PutValue("&=MyTable.Quantity");

                // 3. Configure WorkbookDesigner to use the custom DataTable.
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = workbook
                };

                // The SetDataSource overload that accepts a DataTable uses the DataTable.TableName
                // property to bind the data source name. Ensure the table name matches the marker prefix.
                designer.SetDataSource(dataTable);

                // 4. Process the smart markers.
                designer.Process();

                // 5. Save the resulting workbook.
                string outputPath = "Output.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – do not hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
