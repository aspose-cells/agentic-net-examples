// Title: Implementing ISmartMarkerCallBack and registering it with WorkbookDesigner to receive smart‑marker processing notifications in Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells implement ISmartMarkerCallBack to log smart marker processing | register custom smart marker callback with WorkbookDesigner in .NET | receive detailed smart marker processing events using Aspose.Cells WorkbookDesigner | how to use ISmartMarkerCallBack interface with Aspose.Cells smart markers | Aspose.Cells smart marker callback example with DataTable binding | debug smart markers in Aspose.Cells by implementing ISmartMarkerCallBack
// Tags: ISmartMarkerCallBack implementation Aspose.Cells | WorkbookDesigner smart marker callback registration | smart marker processing notifications .NET | binding DataTable to smart markers Aspose.Cells | saving processed smart markers to XLSX with Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerCallbackDemo
{
    // Implementation of the ISmartMarkerCallBack interface to receive processing notifications
    // The example shows how to create a class that implements the ISmartMarkerCallBack interface, register it via the WorkbookDesigner.CallBack property, bind a DataTable as the data source, process smart markers, and save the resulting workbook to an XLSX file, while outputting detailed information for each processed smart marker.
    public class MySmartMarkerCallback : ISmartMarkerCallBack
    {
        // This method is called for each smart marker that is processed
        public void Process(int sheetIndex, int rowIndex, int colIndex, string tableName, string columnName)
        {
            Console.WriteLine($"[Callback] Processing Smart Marker:");
            Console.WriteLine($"    Sheet Index : {sheetIndex}");
            Console.WriteLine($"    Row Index   : {rowIndex}");
            Console.WriteLine($"    Column Index: {colIndex}");
            Console.WriteLine($"    Table Name  : {tableName}");
            Console.WriteLine($"    Column Name : {columnName}");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new WorkbookDesigner instance
                WorkbookDesigner designer = new WorkbookDesigner();

                // 2. Create a new empty workbook and assign it to the designer
                Workbook workbook = new Workbook();
                designer.Workbook = workbook;

                // 3. Insert a smart marker into the worksheet.
                //    The syntax "&=$Table1.Column1" tells Aspose.Cells to replace this cell
                //    with values from the "Column1" column of the "Table1" data source.
                Worksheet sheet = designer.Workbook.Worksheets[0];
                sheet.Name = "DataSheet";
                sheet.Cells["A1"].PutValue("&=$Table1.Column1");

                // 4. Register the callback implementation with the designer
                designer.CallBack = new MySmartMarkerCallback();

                // 5. Prepare a DataTable as the data source for the smart marker
                DataTable dataTable = new DataTable("Table1");
                dataTable.Columns.Add("Column1", typeof(string));
                dataTable.Rows.Add("First Row");
                dataTable.Rows.Add("Second Row");
                dataTable.Rows.Add("Third Row");

                // 6. Bind the DataTable to the designer
                designer.SetDataSource(dataTable);

                // 7. Process the smart markers.
                //    The boolean parameter indicates whether unrecognized smart markers should be preserved.
                //    Here we set it to false so that only recognized markers are processed.
                designer.Process(false);

                // 8. Save the resulting workbook to a file
                string outputPath = "SmartMarkerCallbackOutput.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception should be reported; do not hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
