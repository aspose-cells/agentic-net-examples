// Title: Log each smart marker merge in Aspose.Cells for .NET using the notify overload and a custom ISmartMarkerCallBack logger
// Common Searches: C# Aspose.Cells how to log smart marker merge events with ISmartMarkerCallBack | using WorkbookDesigner.Process notify parameter to capture smart marker processing in .NET | custom logger for Aspose.Cells smart markers that writes merge details to a file | record smart marker merge information in Excel output using Aspose.Cells example | implementing a smart marker callback to log merge events in C#
// Tags: ISmartMarkerCallBack merge logging | WorkbookDesigner Process notify overload | smart marker merge event logging C# | Aspose.Cells custom callback for smart markers | log smart marker processing to text file

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerNotifyDemo
{
    // Custom logger that implements the smart marker callback interface
    // The example shows how to create a SmartMarkerLogger class that implements ISmartMarkerCallBack and writes a timestamped entry for every smart marker merged. A WorkbookDesigner is configured with a simple template and a DataTable data source, the logger is assigned via the designer's CallBack property, and the markers are processed using the notify overload (true). The resulting workbook is saved as an XLSX file and all merge events are recorded in a text log.
    public class SmartMarkerLogger : ISmartMarkerCallBack
    {
        private readonly string _logFilePath;

        public SmartMarkerLogger(string logFilePath)
        {
            _logFilePath = logFilePath;
            // Ensure the directory exists
            var dir = Path.GetDirectoryName(_logFilePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }
        }

        // This method is invoked for each smart marker that is processed
        public void Process(int sheetIndex, int rowIndex, int columnIndex, string tableName, string columnName)
        {
            string message = $"[{DateTime.Now:O}] Merged smart marker - Sheet:{sheetIndex}, Row:{rowIndex}, Column:{columnIndex}, Table:\"{tableName}\", Column:\"{columnName}\"";
            Console.WriteLine(message);
            try
            {
                File.AppendAllText(_logFilePath, message + Environment.NewLine);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write to log file: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths (adjust as needed)
            string outputExcelPath = "SmartMarkerResult.xlsx";
            string logFilePath = "SmartMarkerMergeLog.txt";

            try
            {
                // 1. Create a workbook designer and a blank workbook (template)
                WorkbookDesigner designer = new WorkbookDesigner();
                Workbook workbook = new Workbook(); // empty workbook
                designer.Workbook = workbook;

                // 2. Build a simple template with smart markers
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;
                // Header
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Age");
                // Smart markers (row 2 onward)
                cells["A2"].PutValue("&=Employees.Name");
                cells["B2"].PutValue("&=Employees.Age");

                // 3. Prepare a data source (DataTable)
                DataTable dt = new DataTable("Employees");
                dt.Columns.Add("Name", typeof(string));
                dt.Columns.Add("Age", typeof(int));
                dt.Rows.Add("John Doe", 30);
                dt.Rows.Add("Jane Smith", 28);
                dt.Rows.Add("Bob Johnson", 45);

                // 4. Set the data source for the designer
                designer.SetDataSource(dt);

                // 5. Attach the custom logger via the CallBack property
                designer.CallBack = new SmartMarkerLogger(logFilePath);

                // 6. Process the smart markers.
                // The boolean parameter 'true' preserves any unrecognized markers (not needed here but demonstrates the overload).
                designer.Process(true);

                // 7. Save the resulting workbook
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);

                Console.WriteLine($"Processing completed. Output saved to \"{outputExcelPath}\".");
                Console.WriteLine($"Merge events logged to \"{logFilePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
