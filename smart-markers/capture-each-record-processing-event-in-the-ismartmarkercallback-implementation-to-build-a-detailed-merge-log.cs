// Title: Capture smart marker merge events with ISmartMarkerCallBack and write a detailed log file using Aspose.Cells for .NET
// Common Searches: how to implement ISmartMarkerCallBack to log smart marker merges in Aspose.Cells C# | record sheet row and column indices for each smart marker processed with WorkbookDesigner | save smart marker merge details to a text file using Aspose.Cells .NET API | debug smart marker processing by capturing callback data in Aspose.Cells | log smart marker merge operations to console and file in C# Aspose.Cells example
// Tags: ISmartMarkerCallBack merge logging | smart marker processing callback Aspose.Cells | log smart marker sheet row column indices | export merge details to txt file C# | WorkbookDesigner data source binding smart markers

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerLoggingDemo
{
    // Implementation of the ISmartMarkerCallBack interface that records every processing event.
    // The example defines a MergeLogger class that implements ISmartMarkerCallBack. For every smart marker processed, it records the sheet, row, column, table name, and column name, writes the entry to the console, and stores it in a read‑only list. The logger is assigned to WorkbookDesigner, which processes a DataTable bound to the markers, saves the merged workbook as an XLSX file, and writes the collected log to a text file.
    public class MergeLogger : ISmartMarkerCallBack
    {
        private readonly List<string> _entries = new List<string>();

        // This method is called by Aspose.Cells for each smart marker that is processed.
        public void Process(int sheetIndex, int rowIndex, int colIndex, string tableName, string columnName)
        {
            string entry = $"Sheet:{sheetIndex}, Row:{rowIndex}, Column:{colIndex}, Table:\"{tableName}\", Column:\"{columnName}\"";
            _entries.Add(entry);
            // Also write to console for immediate feedback.
            Console.WriteLine(entry);
        }

        // Expose the collected log as a read‑only list.
        public IReadOnlyList<string> Log => _entries.AsReadOnly();
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare a workbook with smart markers.
                WorkbookDesigner designer = new WorkbookDesigner();
                Workbook workbook = new Workbook(); // creates an empty workbook
                Worksheet sheet = workbook.Worksheets[0];

                // Insert smart markers that reference a table named "Table1".
                sheet.Cells["A1"].PutValue("&=$Table1.Column1");
                sheet.Cells["A2"].PutValue("&=$Table1.Column2");
                sheet.Cells["B1"].PutValue("Static Text"); // just to show mixed content

                // Assign the workbook to the designer.
                designer.Workbook = workbook;

                // 2. Set up the merge logger and attach it to the designer.
                MergeLogger logger = new MergeLogger();
                designer.CallBack = logger;

                // 3. Create a DataTable that matches the smart marker references.
                DataTable dataTable = new DataTable("Table1");
                dataTable.Columns.Add("Column1", typeof(string));
                dataTable.Columns.Add("Column2", typeof(string));

                // Populate the table with sample rows.
                dataTable.Rows.Add("First Row - Col1", "First Row - Col2");
                dataTable.Rows.Add("Second Row - Col1", "Second Row - Col2");
                dataTable.Rows.Add("Third Row - Col1", "Third Row - Col2");

                // 4. Bind the data source to the designer.
                designer.SetDataSource(dataTable);

                // 5. Process the smart markers. The 'false' argument means unrecognized markers are not preserved.
                designer.Process(false);

                // 6. Save the resulting workbook.
                string outputWorkbookPath = "MergedOutput.xlsx";
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputWorkbookPath}\".");

                // 7. Write the detailed merge log to a text file.
                string logPath = "MergeLog.txt";
                File.WriteAllLines(logPath, logger.Log);
                Console.WriteLine($"Merge log written to \"{logPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected error should be reported; do not hide failures.
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
