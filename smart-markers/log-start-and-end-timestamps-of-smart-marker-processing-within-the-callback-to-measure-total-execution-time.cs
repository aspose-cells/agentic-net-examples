// Title: C# example: Log start and end timestamps of smart marker processing using ISmartMarkerCallBack in Aspose.Cells
// Common Searches: how to log start and end time of smart marker processing in Aspose.Cells C# | using ISmartMarkerCallBack to measure smart marker execution duration | retrieve total processing time after WorkbookDesigner.Process in .NET | example of timestamp logging in Aspose.Cells smart marker callback | calculate smart marker processing time with Aspose.Cells API
// Tags: ISmartMarkerCallBack timestamp logging C# | WorkbookDesigner smart marker timing | Aspose.Cells smart marker callback performance | measure smart marker execution time .NET | log smart marker timestamps

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerTimingDemo
{
    // Callback implementation to log timestamps during smart marker processing
    // The sample implements a SmartMarkerTimerCallback that records the first call timestamp as the start time and updates the end time on each callback invocation. After processing smart markers with WorkbookDesigner, the program prints the total duration, start, and end timestamps in ISO‑8601 format, then saves the resulting workbook.
    public class SmartMarkerTimerCallback : ISmartMarkerCallBack
    {
        private DateTime? _startTime;
        private DateTime? _endTime;
        private bool _hasStarted;

        public void Process(int sheetIndex, int rowIndex, int columnIndex, string tableName, string columnName)
        {
            // Record start time on the first invocation
            if (!_hasStarted)
            {
                _startTime = DateTime.Now;
                _hasStarted = true;
                Console.WriteLine($"[Callback] Smart marker processing started at {_startTime:O}");
            }

            // Record end time on each invocation (the last call will hold the final timestamp)
            _endTime = DateTime.Now;

            // Optional: detailed per‑cell logging
            Console.WriteLine($"[Callback] Sheet:{sheetIndex} Row:{rowIndex} Column:{columnIndex} Table:\"{tableName}\" Column:\"{columnName}\"");
        }

        // Expose the captured timestamps
        public DateTime? StartTime => _startTime;
        public DateTime? EndTime => _endTime;
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths for template and output files
            const string templatePath = "SmartMarkerTemplate.xlsx";
            const string outputPath = "SmartMarkerProcessed.xlsx";

            // Ensure a template workbook with smart markers exists
            if (!System.IO.File.Exists(templatePath))
            {
                CreateTemplateWorkbook(templatePath);
                Console.WriteLine($"Template workbook created at \"{templatePath}\".");
            }

            // Load the template workbook
            Workbook templateWorkbook = new Workbook(templatePath);

            // Initialize WorkbookDesigner with the loaded workbook
            WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);

            // Prepare a simple data source
            DataTable data = new DataTable("Products");
            data.Columns.Add("Name", typeof(string));
            data.Columns.Add("Price", typeof(double));
            data.Rows.Add("Apple", 1.20);
            data.Rows.Add("Banana", 0.80);
            data.Rows.Add("Cherry", 2.50);

            // Set the data source for the designer
            designer.SetDataSource(data);

            // Attach the callback that will log timestamps
            SmartMarkerTimerCallback callback = new SmartMarkerTimerCallback();
            designer.CallBack = callback;

            // Process smart markers (preserve unrecognized markers)
            designer.Process(true);

            // After processing, output the captured start and end timestamps
            if (callback.StartTime.HasValue && callback.EndTime.HasValue)
            {
                Console.WriteLine();
                Console.WriteLine($"Smart marker processing total duration: {(callback.EndTime.Value - callback.StartTime.Value).TotalMilliseconds} ms");
                Console.WriteLine($"Start Time: {callback.StartTime:O}");
                Console.WriteLine($"End   Time: {callback.EndTime:O}");
            }
            else
            {
                Console.WriteLine("Callback did not record timestamps.");
            }

            // Save the processed workbook
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Processed workbook saved to \"{outputPath}\".");
        }

        // Helper method to create a minimal template workbook containing smart markers
        private static void CreateTemplateWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Insert smart markers that reference the data source columns
            cells["A1"].PutValue("&=Products.Name");
            cells["B1"].PutValue("&=Products.Price");
            // Add a formula that will be repeated for each data row
            cells["C1"].PutValue("=B2*1.1"); // Example: price with 10% markup

            // Save the template
            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}
