// Title: C# example: catch and log exceptions from WorkbookDesigner.Process when smart marker syntax is invalid using Aspose.Cells
// Common Searches: how to handle WorkbookDesigner.Process errors caused by bad smart marker syntax in C# | Aspose.Cells log smart marker processing exceptions to a file | C# try‑catch around WorkbookDesigner.Process for malformed smart markers | detect and log smart marker syntax issues with Aspose.Cells WorkbookDesigner | save processing errors from Aspose.Cells smart markers to a log file
// Tags: WorkbookDesigner.Process exception handling | Aspose.Cells smart marker syntax error logging | C# try-catch for smart marker processing | log processing failures Aspose.Cells | detect malformed smart markers Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The sample checks that a template workbook exists, loads it with Aspose.Cells, optionally lists detected smart markers, binds a DataTable as the data source, and then calls WorkbookDesigner.Process inside a try‑catch block. If the smart marker syntax is malformed, the exception details are written to a log file and an error message is shown; otherwise the processed workbook is saved to the specified output path.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the template and the output workbook.
        const string templatePath = "template.xlsx";
        const string outputPath = "output.xlsx";
        const string logPath = "process_errors.log";

        // Verify that the template file exists before proceeding.
        if (!File.Exists(templatePath))
        {
            Console.Error.WriteLine($"[Error] Template file not found: {templatePath}");
            return;
        }

        try
        {
            // Load the workbook that contains smart markers.
            Workbook workbook = new Workbook(templatePath);
            WorkbookDesigner designer = new WorkbookDesigner(workbook);

            // Optional: display all smart markers detected in the workbook.
            try
            {
                string[] markers = designer.GetSmartMarkers();
                Console.WriteLine("Detected smart markers:");
                foreach (string marker in markers)
                {
                    Console.WriteLine($"  {marker}");
                }
            }
            catch (Exception ex)
            {
                // GetSmartMarkers itself can throw if the workbook is corrupted.
                Console.Error.WriteLine("[Warning] Unable to retrieve smart markers:");
                Console.Error.WriteLine(ex.Message);
            }

            // Prepare a simple data source for demonstration purposes.
            DataTable data = new DataTable("Data");
            data.Columns.Add("Name", typeof(string));
            data.Columns.Add("Value", typeof(double));
            data.Rows.Add("Item1", 10.5);
            data.Rows.Add("Item2", 20.0);

            // Bind the data source to the designer.
            designer.SetDataSource(data);

            // Process the smart markers with robust error handling.
            try
            {
                // This call may throw if the smart marker syntax in the template is malformed.
                designer.Process();

                // Save the processed workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"[Info] Workbook processed successfully and saved to: {outputPath}");
            }
            catch (Exception procEx)
            {
                // Log detailed information about the processing failure.
                string errorMessage = $"[{DateTime.Now}] WorkbookDesigner.Process failed: {procEx.Message}{Environment.NewLine}{procEx.StackTrace}{Environment.NewLine}";
                Console.Error.WriteLine("[Error] An exception occurred while processing smart markers:");
                Console.Error.WriteLine(procEx.Message);
                File.AppendAllText(logPath, errorMessage);
                Console.Error.WriteLine($"[Info] Detailed error information written to: {logPath}");
            }
        }
        catch (Exception outerEx)
        {
            // Catch any unexpected exceptions that may arise during setup.
            Console.Error.WriteLine("[Fatal] Unexpected error:");
            Console.Error.WriteLine(outerEx.Message);
            Console.Error.WriteLine(outerEx.StackTrace);
        }
    }
}
