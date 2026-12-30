using System;
using System.IO;
using System.Text;
using System.Reflection;
using Aspose.Cells;

namespace ErrorCheckReportGenerator
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: ErrorCheckReportGenerator.exe <inputWorkbookPath> [outputReportPath]
        /// If outputReportPath is omitted, "ErrorCheckReport.txt" will be created in the same folder as the input file.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Please provide the path to the workbook as the first argument.");
                return;
            }

            string workbookPath = args[0];
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"File not found: {workbookPath}");
                return;
            }

            string reportPath = args.Length > 1
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                               "ErrorCheckReport.txt");

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                StringBuilder reportBuilder = new StringBuilder();

                reportBuilder.AppendLine($"Error‑Checking Report for workbook: {Path.GetFileName(workbookPath)}");
                reportBuilder.AppendLine($"Generated on: {DateTime.Now}");
                reportBuilder.AppendLine(new string('=', 60));

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    reportBuilder.AppendLine();
                    reportBuilder.AppendLine($"Worksheet: {sheet.Name}");
                    reportBuilder.AppendLine(new string('-', 30));

                    ErrorCheckOptionCollection options = sheet.ErrorCheckOptions;
                    if (options == null || options.Count == 0)
                    {
                        reportBuilder.AppendLine("No error‑checking options defined.");
                        continue;
                    }

                    for (int i = 0; i < options.Count; i++)
                    {
                        ErrorCheckOption option = options[i];
                        reportBuilder.AppendLine($"Option #{i + 1}:");

                        // Enumerate all possible ErrorCheckType values
                        foreach (ErrorCheckType checkType in Enum.GetValues(typeof(ErrorCheckType)))
                        {
                            bool isEnabled;
                            try
                            {
                                isEnabled = IsErrorCheckEnabled(option, checkType);
                            }
                            catch
                            {
                                // If the API does not support the check type, skip it
                                continue;
                            }

                            if (isEnabled)
                            {
                                string rangesText = GetOptionRangesText(option);
                                reportBuilder.AppendLine($"  • {checkType} : Enabled");
                                if (!string.IsNullOrEmpty(rangesText))
                                {
                                    reportBuilder.AppendLine($"      Ranges: {rangesText}");
                                }
                            }
                        }
                    }
                }

                // Write the report to file
                File.WriteAllText(reportPath, reportBuilder.ToString(), Encoding.UTF8);
                Console.WriteLine($"Report successfully written to: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Determines whether a specific error‑check type is enabled for the given option.
        /// Uses reflection to stay compatible with different Aspose.Cells versions.
        /// </summary>
        private static bool IsErrorCheckEnabled(ErrorCheckOption option, ErrorCheckType type)
        {
            // Try method named "GetErrorCheck"
            MethodInfo getMethod = option.GetType().GetMethod("GetErrorCheck", new[] { typeof(ErrorCheckType) });
            if (getMethod != null && getMethod.ReturnType == typeof(bool))
            {
                return (bool)getMethod.Invoke(option, new object[] { type });
            }

            // Fallback to method named "IsErrorCheckEnabled"
            MethodInfo isMethod = option.GetType().GetMethod("IsErrorCheckEnabled", new[] { typeof(ErrorCheckType) });
            if (isMethod != null && isMethod.ReturnType == typeof(bool))
            {
                return (bool)isMethod.Invoke(option, new object[] { type });
            }

            // If neither method exists, assume not enabled
            return false;
        }

        /// <summary>
        /// Returns a comma‑separated list of cell ranges that the given ErrorCheckOption applies to.
        /// </summary>
        private static string GetOptionRangesText(ErrorCheckOption option)
        {
            try
            {
                int rangeCount = option.GetCountOfRange();
                if (rangeCount == 0)
                    return string.Empty;

                string[] ranges = new string[rangeCount];
                for (int r = 0; r < rangeCount; r++)
                {
                    // The GetRange method returns a CellArea structure describing the range.
                    CellArea area = option.GetRange(r);
                    string start = CellsHelper.CellIndexToName(area.StartRow, area.StartColumn);
                    string end = CellsHelper.CellIndexToName(area.EndRow, area.EndColumn);
                    ranges[r] = (start == end) ? start : $"{start}:{end}";
                }

                return string.Join(", ", ranges);
            }
            catch
            {
                // If the API version does not expose GetRange, we simply return an empty string.
                return string.Empty;
            }
        }
    }
}