// Title: C# console progress callback for Aspose.Cells smart marker processing with percentage reporting
// Common Searches: how to implement ISmartMarkerCallBack to show progress percentage in Aspose.Cells C# | Aspose.Cells smart marker processing progress callback example for large data tables | C# report smart marker population percentage using WorkbookDesigner callback | track smart marker population progress in Aspose.Cells when processing 50000 rows | display console progress while populating smart markers with Aspose.Cells .NET
// Tags: ISmartMarkerCallBack progress reporting | smart marker population percentage | WorkbookDesigner callback large dataset | Aspose.Cells console progress output | smart markers processing status xlsx

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerProgressDemo
{
    // Implementation of the smart marker callback to report progress.
    // The interface ISmartMarkerCallBack defines a single method Process.
    // The method is called for each cell that is populated by a smart marker.
    // The example defines a SmartMarkerProgressCallback class that implements ISmartMarkerCallBack, counts processed smart‑marker cells, calculates completion percentage based on the total row count, and writes the progress to the console while WorkbookDesigner processes a large data source and saves the result as an XLSX workbook.
    public class SmartMarkerProgressCallback : ISmartMarkerCallBack
    {
        private readonly long _totalRows;
        private long _processedRows;
        private int _lastPercent;

        public SmartMarkerProgressCallback(long totalRows)
        {
            if (totalRows <= 0)
                throw new ArgumentException("Total rows must be greater than zero.", nameof(totalRows));

            _totalRows = totalRows;
            _processedRows = 0;
            _lastPercent = -1;
        }

        // This method is invoked by WorkbookDesigner for each smart‑marker cell.
        // Parameters:
        //   sheetIndex – index of the worksheet being processed
        //   rowIndex   – zero‑based row index of the cell being populated
        //   colIndex   – zero‑based column index of the cell being populated
        //   tableName  – name of the data source table (if any)
        //   columnName – name of the column within the data source
        public void Process(int sheetIndex, int rowIndex, int colIndex, string tableName, string columnName)
        {
            // Increment the count of processed rows.
            // Note: The callback may be called multiple times for the same row
            // (e.g., when multiple columns are populated). To keep the percentage
            // meaningful we count each call as a unit of work.
            _processedRows++;

            // Calculate percentage based on total expected calls.
            int percent = (int)((_processedRows * 100) / _totalRows);
            if (percent != _lastPercent)
            {
                _lastPercent = percent;
                Console.WriteLine($"Smart marker population progress: {percent}% ({_processedRows}/{_totalRows})");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a template workbook with smart markers.
                // -----------------------------------------------------------------
                Workbook templateWorkbook = new Workbook();
                Worksheet ws = templateWorkbook.Worksheets[0];
                Cells cells = ws.Cells;

                // Header row
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Age");
                cells["C1"].PutValue("Salary");

                // Smart marker rows – the markers will be replaced by data source values.
                // The syntax &Table.Column tells Aspose.Cells to repeat the row for each
                // record in the data source.
                cells["A2"].PutValue("&=Employees.Name");
                cells["B2"].PutValue("&=Employees.Age");
                cells["C2"].PutValue("&=Employees.Salary");

                // Mark the range as a smart‑marker range (required for large data sets).
                // The name "_CellsSmartMarkers" is recognized by the engine.
                Aspose.Cells.Range smartRange = ws.Cells.CreateRange("A2:C2");
                smartRange.Name = "_CellsSmartMarkers";

                // -----------------------------------------------------------------
                // 2. Build a large data source (e.g., 50,000 rows).
                // -----------------------------------------------------------------
                const int rowCount = 50000;
                DataTable employeeTable = new DataTable("Employees");
                employeeTable.Columns.Add("Name", typeof(string));
                employeeTable.Columns.Add("Age", typeof(int));
                employeeTable.Columns.Add("Salary", typeof(double));

                for (int i = 1; i <= rowCount; i++)
                {
                    employeeTable.Rows.Add($"Employee {i}", 20 + (i % 30), 30000 + (i * 10));
                }

                // -----------------------------------------------------------------
                // 3. Set up the WorkbookDesigner, assign the data source and the callback.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
                designer.SetDataSource(employeeTable);

                // The callback receives the total number of rows to be processed.
                // We use rowCount as the total work units.
                designer.CallBack = new SmartMarkerProgressCallback(rowCount);

                // -----------------------------------------------------------------
                // 4. Process the smart markers.
                // -----------------------------------------------------------------
                Console.WriteLine("Starting smart marker processing...");
                // The boolean parameter indicates whether to preserve unrecognized markers.
                designer.Process(true);
                Console.WriteLine("Smart marker processing completed.");

                // -----------------------------------------------------------------
                // 5. Save the populated workbook.
                // -----------------------------------------------------------------
                string outputPath = "SmartMarkerPopulationResult.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Result saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
