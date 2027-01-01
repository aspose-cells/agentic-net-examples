using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerNotifyDemo
{
    // Implement the callback interface to receive notifications from smart marker processing
    public class RowInsertNotifier : ISmartMarkerCallBack
    {
        // This method is called by Aspose.Cells during smart marker processing
        // name : the name of the notification (as specified in the smart marker)
        // args : additional arguments passed by the engine (e.g., row index, data object)
        public void Process(int sheetIndex, int rowIndex, int columnIndex, string name, string args)
        {
            if (name == "RowInserted")
            {
                // rowIndex – the zero‑based index of the row that has just been inserted
                Console.WriteLine($"[Notify] Row inserted at index {rowIndex} (Sheet {sheetIndex}).");
                if (!string.IsNullOrEmpty(args))
                {
                    Console.WriteLine($"          Args: {args}");
                }
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare sample data in a DataTable (the data source)
                // ------------------------------------------------------------
                DataTable employees = new DataTable("Employees");
                employees.Columns.Add("Name", typeof(string));
                employees.Columns.Add("Age", typeof(int));

                employees.Rows.Add("John Doe", 30);
                employees.Rows.Add("Jane Smith", 28);
                employees.Rows.Add("Bob Johnson", 45);

                // ------------------------------------------------------------
                // 2. Create a workbook that contains a smart marker with the
                //    Notify parameter. The syntax is:
                //    &=[DataSource].[Field]?Notify=[NotificationName]
                // ------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "Report";

                // Header
                ws.Cells["A1"].PutValue("Employee Report");
                ws.Cells["A2"].PutValue("Name");
                ws.Cells["B2"].PutValue("Age");

                // Smart marker row – it will be repeated for each DataRow in the source
                // The Notify parameter tells the engine to fire a callback named "RowInserted"
                ws.Cells["A3"].PutValue("&=Employees.Name?Notify=RowInserted");
                ws.Cells["B3"].PutValue("&=Employees.Age?Notify=RowInserted");

                // ------------------------------------------------------------
                // 3. Set up the WorkbookDesigner, bind the data source and attach
                //    the notifier implementation.
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(wb);
                designer.SetDataSource(employees);
                designer.CallBack = new RowInsertNotifier(); // enable notifications

                // Process the smart markers – this will insert rows and invoke the notifier
                designer.Process();

                // ------------------------------------------------------------
                // 4. Save the result and optionally display the final sheet content
                // ------------------------------------------------------------
                string outputPath = "SmartMarkerNotifyResult.xlsx";
                wb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // Display the generated rows to verify insertion
                Console.WriteLine("\nGenerated rows:");
                for (int row = 2; row <= ws.Cells.MaxDataRow; row++)
                {
                    string name = ws.Cells[row, 0].StringValue;
                    string age = ws.Cells[row, 1].StringValue;
                    Console.WriteLine($"Row {row - 1}: Name = {name}, Age = {age}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}