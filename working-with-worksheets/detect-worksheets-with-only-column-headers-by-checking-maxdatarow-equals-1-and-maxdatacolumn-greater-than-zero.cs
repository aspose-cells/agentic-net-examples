using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetHeaderDetector
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects a single argument: the path to the Excel workbook to analyze.
        /// The program scans each worksheet and reports those that contain only column headers,
        /// i.e., no data rows (MaxDataRow == -1) but at least one header column (MaxDataColumn >= 0).
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args == null || args.Length != 1)
                {
                    Console.WriteLine("Usage: WorksheetHeaderDetector <path-to-workbook>");
                    return;
                }

                string workbookPath = args[0];

                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded: \"{Path.GetFileName(workbookPath)}\"");

                // Iterate through all worksheets
                bool anyHeaderOnly = false;
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string sheetName = sheet.Name;

                    // Access the Cells collection
                    Cells cells = sheet.Cells;

                    // MaxDataRow returns -1 when there is no cell containing data.
                    // MaxDataColumn returns -1 when there is no cell containing data.
                    int maxDataRow = cells.MaxDataRow;
                    int maxDataColumn = cells.MaxDataColumn;

                    // Determine if the sheet has only column headers
                    // Condition: no data rows (maxDataRow == -1) and at least one header column (maxDataColumn >= 0)
                    if (maxDataRow == -1 && maxDataColumn >= 0)
                    {
                        anyHeaderOnly = true;
                        Console.WriteLine($"[Header‑Only] Worksheet \"{sheetName}\" (Index {i})");
                    }
                    else
                    {
                        Console.WriteLine($"[Data] Worksheet \"{sheetName}\" (Index {i}) – MaxDataRow: {maxDataRow}, MaxDataColumn: {maxDataColumn}");
                    }
                }

                if (!anyHeaderOnly)
                {
                    Console.WriteLine("No worksheets containing only column headers were found.");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and display details
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}