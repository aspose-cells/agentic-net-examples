// Title: C# program using Aspose.Cells to detect formulas that reference named ranges on hidden worksheets and generate a remediation report
// Common Searches: Aspose.Cells C# find formulas that use hidden worksheet named ranges | list Excel formulas referencing hidden sheet names with Aspose.Cells .NET | generate remediation report for hidden named ranges in an Excel workbook using C# | detect hidden worksheet visibility and named range usage in Aspose.Cells | how to scan all formulas for hidden named range references in .NET
// Tags: detect hidden worksheet named ranges Aspose.Cells | scan Excel formulas for hidden name references C# | remediation report generation Aspose.Cells .NET | worksheet visibility check Aspose.Cells API | named range extraction from hidden sheets C#

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, identifies worksheets that are hidden, collects both local and global named ranges defined on those hidden sheets, scans every cell formula across the workbook for references to those hidden names, and builds a detailed remediation report that lists each offending formula and provides step‑by‑step corrective actions. The report is printed to the console and saved as a text file.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <path-to-workbook>");
            return;
        }

        string workbookPath = args[0];
        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: File not found - {workbookPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(workbookPath);

            // Step 1: Identify hidden worksheets
            var hiddenSheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet ws = workbook.Worksheets[i];
                // Worksheet.IsVisible is a bool; false means hidden or very hidden
                if (!ws.IsVisible)
                {
                    hiddenSheetNames.Add(ws.Name);
                }
            }

            // Collect named ranges that are defined on hidden worksheets
            var hiddenNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase); // name -> sheet name

            // Use the NameCollection from the workbook's worksheets
            NameCollection nameCollection = workbook.Worksheets.Names;
            foreach (Name name in nameCollection)
            {
                // Determine if the name is worksheet‑scoped (local) or workbook‑scoped (global)
                bool isLocal = name.SheetIndex >= 0; // SheetIndex >= 0 indicates a local name

                if (isLocal)
                {
                    // Resolve the sheet the name belongs to
                    string sheetName = workbook.Worksheets[name.SheetIndex].Name;
                    if (hiddenSheetNames.Contains(sheetName) && !string.IsNullOrWhiteSpace(name.Text))
                    {
                        hiddenNames[name.Text] = sheetName;
                    }
                }
                else // Global name
                {
                    string refersTo = name.RefersTo;
                    if (!string.IsNullOrEmpty(refersTo))
                    {
                        // Extract sheet name from the RefersTo string (e.g., =HiddenSheet!A1:B2)
                        Match m = Regex.Match(refersTo, @"^=([^!]+)!");
                        if (m.Success)
                        {
                            string targetSheet = m.Groups[1].Value.Trim('\'');
                            if (hiddenSheetNames.Contains(targetSheet))
                            {
                                hiddenNames[name.Text] = targetSheet;
                            }
                        }
                    }
                }
            }

            if (hiddenNames.Count == 0)
            {
                Console.WriteLine("No named ranges were found on hidden worksheets.");
                return;
            }

            // Step 2: Scan all formulas for references to those hidden names
            var findings = new List<string>();
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Cells cells = ws.Cells;
                foreach (Cell cell in cells)
                {
                    if (!string.IsNullOrEmpty(cell.Formula))
                    {
                        foreach (var kvp in hiddenNames)
                        {
                            string name = kvp.Key;
                            // Use word boundary to avoid partial matches (e.g., MyName vs MyName2)
                            if (Regex.IsMatch(cell.Formula, $@"\b{name}\b", RegexOptions.IgnoreCase))
                            {
                                string report = $"Worksheet: '{ws.Name}' Cell: {cell.Name} Formula: \"{cell.Formula}\" references hidden name '{name}' defined in hidden sheet '{kvp.Value}'.";
                                findings.Add(report);
                            }
                        }
                    }
                }
            }

            // Step 3: Generate remediation plan
            if (findings.Count == 0)
            {
                Console.WriteLine("No formulas reference named ranges defined in hidden worksheets.");
                return;
            }

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("=== Remediation Report ===");
            sb.AppendLine($"Workbook: {Path.GetFileName(workbookPath)}");
            sb.AppendLine($"Generated on: {DateTime.Now}");
            sb.AppendLine();
            sb.AppendLine("Detected Issues:");
            foreach (string line in findings)
            {
                sb.AppendLine("- " + line);
            }
            sb.AppendLine();
            sb.AppendLine("Suggested Remediation Steps:");
            sb.AppendLine("1. Review each hidden worksheet that defines a named range.");
            sb.AppendLine("   a) If the worksheet should remain hidden, consider converting the named range to a direct cell/range reference in the formulas.");
            sb.AppendLine("   b) If the named range is required, unhide the worksheet (set Worksheet.IsVisible = true) or change its visibility after updating dependent formulas.");
            sb.AppendLine("2. For each formula listed above, replace the hidden name with an explicit range reference, e.g., replace =MyHiddenName+1 with =HiddenSheet!A1:B2+1.");
            sb.AppendLine("3. After modifications, recalculate the workbook:");
            sb.AppendLine("   workbook.CalculateFormula();");
            sb.AppendLine("4. Save the updated workbook to a new file to preserve the original.");
            sb.AppendLine();
            sb.AppendLine("=== End of Report ===");

            // Output to console
            Console.WriteLine(sb.ToString());

            // Optionally write to a file next to the workbook
            string reportPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "HiddenNameRemediationReport.txt");
            File.WriteAllText(reportPath, sb.ToString());
            Console.WriteLine($"Report saved to: {reportPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
