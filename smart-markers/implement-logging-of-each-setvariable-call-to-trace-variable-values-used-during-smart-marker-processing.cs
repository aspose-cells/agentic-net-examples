// Title: Log each WorkbookDesigner.SetVariable call to trace smart‑marker values in Aspose.Cells for .NET
// Common Searches: c# how to log WorkbookDesigner SetVariable values with Aspose.Cells | trace smart marker variable assignments during Aspose.Cells processing | debug Aspose.Cells smart markers by recording SetVariable calls | custom logger for Aspose.Cells WorkbookDesigner variable binding | record data source details when using SetVariable in Aspose.Cells
// Tags: WorkbookDesigner SetVariable logging | smart marker variable tracing Aspose.Cells | Aspose.Cells custom logging wrapper | C# log smart marker data sources | Aspose.Cells SetDataSource debug output

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerLoggingDemo
{
    // Provides a C# wrapper around Aspose.Cells WorkbookDesigner that logs every SetVariable invocation, captures a concise representation of the supplied value (DataTable, DataSet, array or primitive), forwards the data source to the underlying designer, and writes any processing errors to a configurable TextWriter.
    public class LoggingWorkbookDesigner : IDisposable
    {
        private readonly WorkbookDesigner _designer;
        private readonly TextWriter _logWriter;

        /// <param name="workbook">The workbook to be processed.</param>
        /// <param name="logWriter">A TextWriter where log entries will be written. If null, Console.Out is used.</param>
        public LoggingWorkbookDesigner(Workbook workbook, TextWriter? logWriter = null)
        {
            _designer = new WorkbookDesigner(workbook);
            _logWriter = logWriter ?? Console.Out;
        }

        /// <param name="variableName">The name of the variable used in smart markers.</param>
        /// <param name="value">The value assigned to the variable.</param>
        public void SetVariable(string variableName, object value)
        {
            string valueRepresentation = GetValueRepresentation(value);
            _logWriter.WriteLine($"[SetVariable] Variable: \"{variableName}\", Value: {valueRepresentation}");

            try
            {
                switch (value)
                {
                    case DataTable dt:
                        // Bind DataTable to the variable name
                        _designer.SetDataSource(variableName, dt);
                        break;
                    case DataSet ds:
                        // Bind DataSet to the variable name
                        _designer.SetDataSource(variableName, ds);
                        break;
                    default:
                        // Bind primitive or other objects to the variable name
                        _designer.SetDataSource(variableName, value);
                        break;
                }
            }
            catch (Exception ex)
            {
                _logWriter.WriteLine($"[Error] Setting variable \"{variableName}\": {ex.Message}");
            }
        }

        public void Process()
        {
            try
            {
                _designer.Process();
            }
            catch (Exception ex)
            {
                _logWriter.WriteLine($"[Error] Processing workbook: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Gets the underlying Workbook instance (after processing).
        /// </summary>
        public Workbook Workbook => _designer.Workbook;

        /// <summary>
        /// Releases resources used by the wrapper.
        /// </summary>
        public void Dispose()
        {
            if (_logWriter != Console.Out)
            {
                _logWriter.Dispose();
            }
        }

        /// <summary>
        /// Creates a concise string representation of the supplied value for logging.
        /// Handles DataTable, DataSet, primitive types and arrays.
        /// </summary>
        private string GetValueRepresentation(object value)
        {
            if (value == null)
                return "null";

            return value switch
            {
                DataTable dt => $"DataTable[Rows={dt.Rows.Count}, Columns={dt.Columns.Count}]",
                DataSet ds => $"DataSet[Tables={ds.Tables.Count}]",
                Array arr => $"Array[Length={arr.Length}]",
                _ => value.ToString() ?? "null"
            };
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths (adjust as needed)
            string templatePath = "SmartMarkerTemplate.xlsx";
            string outputPath = "SmartMarkerResult.xlsx";
            string logPath = "SetVariableLog.txt";

            try
            {
                // Ensure the template exists; if not, create a simple one programmatically.
                if (!File.Exists(templatePath))
                {
                    CreateTemplateWorkbook(templatePath);
                    Console.WriteLine($"Template workbook created at \"{templatePath}\".");
                }

                // Load the template workbook
                Workbook workbook = new Workbook(templatePath);

                // Open a log file for writing
                using (var logWriter = new StreamWriter(logPath, false))
                using (var loggingDesigner = new LoggingWorkbookDesigner(workbook, logWriter))
                {
                    // Prepare sample data
                    DataTable peopleTable = CreateSampleDataTable();

                    // Set variables with logging
                    loggingDesigner.SetVariable("People", peopleTable);
                    loggingDesigner.SetVariable("ReportTitle", "Employee Report");
                    loggingDesigner.SetVariable("GeneratedOn", DateTime.Now);

                    // Process smart markers
                    loggingDesigner.Process();

                    // Save the processed workbook
                    loggingDesigner.Workbook.Save(outputPath);
                    Console.WriteLine($"Processed workbook saved to \"{outputPath}\".");
                    Console.WriteLine($"SetVariable calls logged to \"{logPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple workbook containing smart markers for demonstration.
        /// </summary>
        private static void CreateTemplateWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Title
            cells["A1"].PutValue("&=ReportTitle");
            var styleA1 = cells["A1"].GetStyle();
            styleA1.Font.IsBold = true;
            styleA1.Font.Size = 14;
            cells["A1"].SetStyle(styleA1);

            // Generation date
            cells["A2"].PutValue("Generated on: &=GeneratedOn");

            // Header for table
            cells["A4"].PutValue("Name");
            cells["B4"].PutValue("Age");

            // Smart marker rows (repeat for each record in People)
            cells["A5"].PutValue("&=People.Name");
            cells["B5"].PutValue("&=People.Age");

            // Save the template
            wb.Save(path);
        }

        /// <summary>
        /// Generates a DataTable with sample data to be used with smart markers.
        /// </summary>
        private static DataTable CreateSampleDataTable()
        {
            DataTable dt = new DataTable("People");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Age", typeof(int));

            dt.Rows.Add("John Doe", 30);
            dt.Rows.Add("Jane Smith", 27);
            dt.Rows.Add("Bob Johnson", 45);

            return dt;
        }
    }
}
