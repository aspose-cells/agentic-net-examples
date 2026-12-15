// Title: C# example: Log each PivotTable's RefreshDate from all worksheets using Aspose.Cells
// Common Searches: how to get pivot table refresh date with Aspose.Cells in C# | iterate through all worksheets and list pivot tables refresh timestamps using Aspose.Cells | write pivot table refresh dates to a text file in a .NET console application | Aspose.Cells C# export pivot table metadata to a log file | detect missing pivot tables when processing an Excel workbook with Aspose.Cells
// Tags: Aspose.Cells pivot RefreshDate extraction | C# iterate workbook worksheets for pivots | export pivot table metadata to log file | detect absent pivot tables Aspose.Cells | Aspose.Cells console logging of pivot information

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotRefreshLogger
{
    // The sample loads an Excel workbook with Aspose.Cells, walks through every worksheet, finds each PivotTable, retrieves its RefreshDate, and writes the worksheet name, pivot name, and refresh timestamp to a text log (and the console). It also handles workbooks with no pivots and logs any processing errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: PivotRefreshLogger <inputWorkbookPath> [outputLogPath]");
                return;
            }

            string inputPath = args[0];
            string logPath = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "PivotRefreshLog.txt");

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Ensure the Aspose.Cells license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Open the log file for writing (overwrite any existing content)
                    using (StreamWriter writer = new StreamWriter(logPath, false))
                    {
                        writer.WriteLine($"Pivot Table Refresh Log - Generated on {DateTime.Now}");
                        writer.WriteLine($"Source Workbook: {Path.GetFullPath(inputPath)}");
                        writer.WriteLine(new string('-', 80));

                        bool anyPivotFound = false;

                        // Iterate through all worksheets
                        foreach (Worksheet sheet in workbook.Worksheets)
                        {
                            // Access the collection of pivot tables on the current worksheet
                            PivotTableCollection pivots = sheet.PivotTables;

                            // If there are no pivot tables on this sheet, continue
                            if (pivots == null || pivots.Count == 0)
                                continue;

                            // Process each pivot table
                            foreach (PivotTable pivot in pivots)
                            {
                                anyPivotFound = true;
                                // Retrieve the refresh date; if the pivot has never been refreshed, the default is DateTime.MinValue
                                DateTime refreshDate = pivot.RefreshDate;

                                // Build a readable line
                                string line = $"Worksheet: \"{sheet.Name}\", PivotTable: \"{pivot.Name}\", RefreshDate: {refreshDate}";

                                // Write to log
                                writer.WriteLine(line);
                                Console.WriteLine(line);
                            }
                        }

                        if (!anyPivotFound)
                        {
                            writer.WriteLine("No PivotTables were found in the workbook.");
                            Console.WriteLine("No PivotTables were found in the workbook.");
                        }
                    }
                }

                Console.WriteLine($"Log successfully written to \"{logPath}\".");
            }
            catch (Exception ex)
            {
                // Log the exception details to the console and to the log file (if possible)
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());

                try
                {
                    File.AppendAllText(logPath, $"ERROR: {DateTime.Now} - {ex.ToString()}{Environment.NewLine}");
                }
                catch
                {
                    // If writing to the log also fails, there's nothing more we can do.
                }
            }
        }
    }
}
