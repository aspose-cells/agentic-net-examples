using System;
using System.IO;
using Aspose.Cells;

namespace PaperDimensionsComparer
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   0 - Path to the Excel workbook file.
        ///   1 - Name (or index) of the first worksheet to compare.
        ///   2 - Name (or index) of the second worksheet to compare.
        /// </summary>
        static void Main(string[] args)
        {
            const string logFileName = "PaperDimensionsComparisonLog.txt";

            // Ensure a clean log file at each run.
            if (File.Exists(logFileName))
                File.Delete(logFileName);

            void Log(string message)
            {
                Console.WriteLine(message);
                File.AppendAllText(logFileName, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} - {message}{Environment.NewLine}");
            }

            try
            {
                // Validate arguments.
                if (args.Length < 3)
                {
                    Log("Insufficient arguments. Usage: PaperDimensionsComparer.exe <workbookPath> <sheet1> <sheet2>");
                    return;
                }

                string workbookPath = args[0];
                string sheetIdentifier1 = args[1];
                string sheetIdentifier2 = args[2];

                if (!File.Exists(workbookPath))
                {
                    Log($"Workbook file not found: {workbookPath}");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Log($"Workbook loaded: {workbookPath}");

                // Resolve worksheets (by name or by zero‑based index).
                Worksheet ws1 = GetWorksheet(workbook, sheetIdentifier1);
                Worksheet ws2 = GetWorksheet(workbook, sheetIdentifier2);

                if (ws1 == null || ws2 == null)
                {
                    Log("One or both worksheets could not be resolved. Comparison aborted.");
                    return;
                }

                Log($"Comparing worksheets: \"{ws1.Name}\" (Index {ws1.Index}) vs \"{ws2.Name}\" (Index {ws2.Index})");

                // Retrieve PageSetup objects.
                PageSetup ps1 = ws1.PageSetup;
                PageSetup ps2 = ws2.PageSetup;

                // Compare PaperSize (enum), PaperWidth, PaperHeight, and Orientation.
                CompareProperty("PaperSize", ps1.PaperSize.ToString(), ps2.PaperSize.ToString(), Log);
                CompareProperty("Orientation", ps1.Orientation.ToString(), ps2.Orientation.ToString(), Log);
                CompareDoubleProperty("PaperWidth (points)", ps1.PaperWidth, ps2.PaperWidth, Log);
                CompareDoubleProperty("PaperHeight (points)", ps1.PaperHeight, ps2.PaperHeight, Log);
                CompareDoubleProperty("TopMargin (points)", ps1.TopMargin, ps2.TopMargin, Log);
                CompareDoubleProperty("BottomMargin (points)", ps1.BottomMargin, ps2.BottomMargin, Log);
                CompareDoubleProperty("LeftMargin (points)", ps1.LeftMargin, ps2.LeftMargin, Log);
                CompareDoubleProperty("RightMargin (points)", ps1.RightMargin, ps2.RightMargin, Log);

                Log("Comparison completed.");
            }
            catch (Exception ex)
            {
                Log($"Unexpected error: {ex.Message}");
                Log($"StackTrace: {ex.StackTrace}");
            }
        }

        /// <summary>
        /// Retrieves a worksheet from the workbook using either its name or its zero‑based index.
        /// Returns null if the worksheet cannot be found.
        /// </summary>
        private static Worksheet GetWorksheet(Workbook workbook, string identifier)
        {
            // Try by name first.
            Worksheet ws = workbook.Worksheets[identifier];
            if (ws != null)
                return ws;

            // If not found by name, try parsing as integer index.
            if (int.TryParse(identifier, out int index))
            {
                if (index >= 0 && index < workbook.Worksheets.Count)
                    return workbook.Worksheets[index];
            }

            // Worksheet not found.
            return null;
        }

        /// <summary>
        /// Compares two string properties and logs the result.
        /// </summary>
        private static void CompareProperty(string propertyName, string value1, string value2, Action<string> log)
        {
            if (value1 == value2)
                log($"{propertyName}: SAME ({value1})");
            else
                log($"{propertyName}: DIFFERENT (Worksheet1 = {value1} | Worksheet2 = {value2})");
        }

        /// <summary>
        /// Compares two double properties with a tolerance and logs the result.
        /// </summary>
        private static void CompareDoubleProperty(string propertyName, double val1, double val2, Action<string> log, double tolerance = 0.001)
        {
            if (Math.Abs(val1 - val2) <= tolerance)
                log($"{propertyName}: SAME ({val1:F3})");
            else
                log($"{propertyName}: DIFFERENT (Worksheet1 = {val1:F3} | Worksheet2 = {val2:F3})");
        }
    }
}