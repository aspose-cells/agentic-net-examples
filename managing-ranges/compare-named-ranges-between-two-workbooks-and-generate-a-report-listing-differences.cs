using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace NamedRangeComparer
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input workbook paths
                string workbookPath1;
                string workbookPath2;

                if (args.Length >= 2)
                {
                    workbookPath1 = args[0];
                    workbookPath2 = args[1];
                }
                else
                {
                    Console.WriteLine("Please enter the full path for the first workbook:");
                    workbookPath1 = Console.ReadLine()?.Trim();

                    Console.WriteLine("Please enter the full path for the second workbook:");
                    workbookPath2 = Console.ReadLine()?.Trim();
                }

                // Validate file existence
                if (string.IsNullOrEmpty(workbookPath1) || !File.Exists(workbookPath1))
                {
                    Console.WriteLine($"Error: The first workbook path is invalid or the file does not exist: {workbookPath1}");
                    return;
                }

                if (string.IsNullOrEmpty(workbookPath2) || !File.Exists(workbookPath2))
                {
                    Console.WriteLine($"Error: The second workbook path is invalid or the file does not exist: {workbookPath2}");
                    return;
                }

                // Load workbooks
                Workbook wb1;
                Workbook wb2;
                try
                {
                    wb1 = new Workbook(workbookPath1);
                    wb2 = new Workbook(workbookPath2);
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine($"Failed to load workbooks: {loadEx.Message}");
                    return;
                }

                // Extract named ranges into dictionaries (name -> RefersTo)
                var namedRanges1 = GetNamedRanges(wb1);
                var namedRanges2 = GetNamedRanges(wb2);

                // Prepare report data
                var reportRows = new List<ReportRow>();

                // Compare names present in the first workbook
                foreach (var kvp in namedRanges1)
                {
                    string name = kvp.Key;
                    string refersTo1 = kvp.Value;

                    if (namedRanges2.TryGetValue(name, out string refersTo2))
                    {
                        if (!string.Equals(refersTo1, refersTo2, StringComparison.OrdinalIgnoreCase))
                        {
                            reportRows.Add(new ReportRow
                            {
                                Name = name,
                                RefersToWorkbook1 = refersTo1,
                                RefersToWorkbook2 = refersTo2,
                                Status = "Different reference"
                            });
                        }
                        else
                        {
                            // Identical named range – include for completeness
                            reportRows.Add(new ReportRow
                            {
                                Name = name,
                                RefersToWorkbook1 = refersTo1,
                                RefersToWorkbook2 = refersTo2,
                                Status = "Identical"
                            });
                        }
                    }
                    else
                    {
                        reportRows.Add(new ReportRow
                        {
                            Name = name,
                            RefersToWorkbook1 = refersTo1,
                            RefersToWorkbook2 = "",
                            Status = "Only in Workbook 1"
                        });
                    }
                }

                // Names only in the second workbook
                foreach (var kvp in namedRanges2)
                {
                    string name = kvp.Key;
                    if (!namedRanges1.ContainsKey(name))
                    {
                        reportRows.Add(new ReportRow
                        {
                            Name = name,
                            RefersToWorkbook1 = "",
                            RefersToWorkbook2 = kvp.Value,
                            Status = "Only in Workbook 2"
                        });
                    }
                }

                // Output to console
                Console.WriteLine("\nNamed Range Comparison Report");
                Console.WriteLine("------------------------------------------------------------");
                Console.WriteLine("{0,-30} {1,-20} {2,-20} {3}", "Name", "Workbook1 RefersTo", "Workbook2 RefersTo", "Status");
                Console.WriteLine(new string('-', 90));
                foreach (var row in reportRows)
                {
                    Console.WriteLine("{0,-30} {1,-20} {2,-20} {3}",
                        Truncate(row.Name, 30),
                        Truncate(row.RefersToWorkbook1, 20),
                        Truncate(row.RefersToWorkbook2, 20),
                        row.Status);
                }

                // Create Excel report workbook
                Workbook reportWb = new Workbook();
                Worksheet reportSheet = reportWb.Worksheets[0];
                Cells cells = reportSheet.Cells;

                // Header
                cells[0, 0].PutValue("Named Range");
                cells[0, 1].PutValue("Workbook 1 RefersTo");
                cells[0, 2].PutValue("Workbook 2 RefersTo");
                cells[0, 3].PutValue("Status");

                // Apply a simple style to header
                Style headerStyle = reportWb.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                // Use CellShading flag for background fill (compatible with all versions)
                StyleFlag flag = new StyleFlag { Font = true, CellShading = true };
                cells.CreateRange("A1:D1").ApplyStyle(headerStyle, flag);

                // Fill data rows
                int rowIndex = 1;
                foreach (var row in reportRows)
                {
                    cells[rowIndex, 0].PutValue(row.Name);
                    cells[rowIndex, 1].PutValue(row.RefersToWorkbook1);
                    cells[rowIndex, 2].PutValue(row.RefersToWorkbook2);
                    cells[rowIndex, 3].PutValue(row.Status);
                    rowIndex++;
                }

                // Auto-fit columns for better readability
                for (int col = 0; col <= 3; col++)
                {
                    reportSheet.AutoFitColumn(col);
                }

                // Save the report
                string reportPath = Path.Combine(Environment.CurrentDirectory, "NamedRangeComparisonReport.xlsx");
                try
                {
                    reportWb.Save(reportPath, SaveFormat.Xlsx);
                    Console.WriteLine($"\nReport saved to: {reportPath}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save report: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Retrieves all named ranges from the given workbook as a dictionary.
        /// </summary>
        private static Dictionary<string, string> GetNamedRanges(Workbook workbook)
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            NameCollection names = workbook.Worksheets.Names;

            for (int i = 0; i < names.Count; i++)
            {
                Name name = names[i];
                string rangeName = name.Text ?? string.Empty;
                if (!string.IsNullOrEmpty(rangeName))
                {
                    dict[rangeName] = name.RefersTo;
                }
            }

            return dict;
        }

        /// <summary>
        /// Truncates a string to the specified max length, adding ellipsis if needed.
        /// </summary>
        private static string Truncate(string value, int maxLength)
        {
            if (string.IsNullOrEmpty(value)) return "";
            return value.Length <= maxLength ? value : value.Substring(0, maxLength - 3) + "...";
        }

        /// <summary>
        /// Simple DTO for report rows.
        /// </summary>
        private class ReportRow
        {
            public string Name { get; set; } = string.Empty;
            public string RefersToWorkbook1 { get; set; } = string.Empty;
            public string RefersToWorkbook2 { get; set; } = string.Empty;
            public string Status { get; set; } = string.Empty;
        }
    }
}