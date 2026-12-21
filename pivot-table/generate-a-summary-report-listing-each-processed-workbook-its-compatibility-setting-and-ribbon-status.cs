// Title: Generate a CSV report of workbook CheckCompatibility flag and ribbon visibility using Aspose.Cells for .NET
// Common Searches: how to list Excel workbook compatibility mode and ribbon visibility with Aspose.Cells in C# | batch read CheckCompatibility setting from multiple Excel files using Aspose.Cells | retrieve ShowRibbon property from Aspose.Cells workbook settings via reflection | export workbook settings to a CSV file with Aspose.Cells .NET library | detect ribbon or tabs visibility in Excel workbooks when using Aspose.Cells API
// Tags: extract workbook compatibility flag Aspose.Cells | reflection-based ribbon visibility extraction | batch workbook metadata processing .NET | export workbook settings to CSV Aspose.Cells | fallback ShowTabs handling Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using System.Reflection;
using Aspose.Cells;

namespace WorkbookSummaryReport
{
    // The utility scans a given folder (or the current directory) for Excel and related workbook files, loads each with Aspose.Cells, reads the CheckCompatibility flag from the workbook settings, uses reflection to obtain the ribbon visibility via the ShowRibbon property (falling back to ShowTabs when necessary), captures any processing errors, and writes a CSV report that lists the file path, compatibility value, ribbon status, and error details.
    class Program
    {
        // Represents a single row in the summary report
        private class ReportEntry
        {
            public string FilePath { get; set; }
            public bool? CheckCompatibility { get; set; }
            public string RibbonStatus { get; set; }
            public string ErrorMessage { get; set; }
        }

        static void Main(string[] args)
        {
            // Determine the folder to scan for workbooks
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported workbook extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".xlsxml", ".ods", ".csv", ".html", ".mht" };

            // Gather all workbook files recursively
            List<string> workbookFiles = new List<string>();
            foreach (string ext in extensions)
            {
                workbookFiles.AddRange(Directory.GetFiles(folderPath, "*" + ext, SearchOption.AllDirectories));
            }

            if (workbookFiles.Count == 0)
            {
                Console.WriteLine("No workbook files found in the specified folder.");
                return;
            }

            List<ReportEntry> report = new List<ReportEntry>();

            Console.WriteLine($"Processing {workbookFiles.Count} workbook(s) in \"{folderPath}\"...");

            foreach (string file in workbookFiles)
            {
                ReportEntry entry = new ReportEntry { FilePath = file };
                try
                {
                    // Load the workbook (auto-detect format)
                    Workbook wb = new Workbook(file);

                    // Retrieve CheckCompatibility setting
                    entry.CheckCompatibility = wb.Settings.CheckCompatibility;

                    // Attempt to retrieve Ribbon status via reflection.
                    // Some versions of Aspose.Cells expose a boolean property named "ShowRibbon".
                    // If it does not exist, we record "Unknown".
                    PropertyInfo ribbonProp = wb.Settings.GetType().GetProperty("ShowRibbon", BindingFlags.Public | BindingFlags.Instance);
                    if (ribbonProp != null && ribbonProp.PropertyType == typeof(bool))
                    {
                        bool ribbonValue = (bool)ribbonProp.GetValue(wb.Settings);
                        entry.RibbonStatus = ribbonValue.ToString();
                    }
                    else
                    {
                        // Fallback: some older APIs expose "ShowTabs" which can be loosely interpreted.
                        PropertyInfo tabsProp = wb.Settings.GetType().GetProperty("ShowTabs", BindingFlags.Public | BindingFlags.Instance);
                        if (tabsProp != null && tabsProp.PropertyType == typeof(bool))
                        {
                            bool tabsValue = (bool)tabsProp.GetValue(wb.Settings);
                            entry.RibbonStatus = tabsValue ? "TabsVisible" : "TabsHidden";
                        }
                        else
                        {
                            entry.RibbonStatus = "Unknown";
                        }
                    }

                    entry.ErrorMessage = string.Empty;
                }
                catch (Exception ex)
                {
                    entry.CheckCompatibility = null;
                    entry.RibbonStatus = "Error";
                    entry.ErrorMessage = ex.Message;
                    Console.WriteLine($"Failed to process \"{file}\": {ex.Message}");
                }

                report.Add(entry);
            }

            // Output to console
            Console.WriteLine();
            Console.WriteLine("Summary Report:");
            Console.WriteLine("File Path,CheckCompatibility,RibbonStatus,ErrorMessage");
            foreach (var e in report)
            {
                Console.WriteLine($"{EscapeCsv(e.FilePath)},{(e.CheckCompatibility.HasValue ? e.CheckCompatibility.Value.ToString() : "N/A")},{e.RibbonStatus},{EscapeCsv(e.ErrorMessage)}");
            }

            // Write CSV file
            string csvPath = Path.Combine(folderPath, "WorkbookSummaryReport.csv");
            try
            {
                using (StreamWriter sw = new StreamWriter(csvPath, false, System.Text.Encoding.UTF8))
                {
                    sw.WriteLine("File Path,Check Compatibility,Ribbon Status,Error Message");
                    foreach (var e in report)
                    {
                        sw.WriteLine($"{EscapeCsv(e.FilePath)},{(e.CheckCompatibility.HasValue ? e.CheckCompatibility.Value.ToString() : "N/A")},{e.RibbonStatus},{EscapeCsv(e.ErrorMessage)}");
                    }
                }
                Console.WriteLine();
                Console.WriteLine($"Report successfully written to \"{csvPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write CSV report: {ex.Message}");
            }
        }

        // Helper to escape CSV fields that may contain commas or quotes
        private static string EscapeCsv(string field)
        {
            if (string.IsNullOrEmpty(field))
                return "";

            if (field.Contains("\""))
                field = field.Replace("\"", "\"\"");

            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n") || field.Contains("\r"))
                return $"\"{field}\"";

            return field;
        }
    }
}
