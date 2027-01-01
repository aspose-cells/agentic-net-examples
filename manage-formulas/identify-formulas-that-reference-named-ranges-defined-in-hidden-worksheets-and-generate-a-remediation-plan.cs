using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace HiddenNamedRangeAnalyzer
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects one optional argument: path to the Excel workbook to analyze.
        /// If omitted, the program looks for "input.xlsx" in the current directory.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Load workbook
            // -----------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Identify hidden worksheets and collect their named ranges
            // -----------------------------------------------------------------
            var hiddenSheetIndices = new HashSet<int>(); // zero‑based indices of hidden sheets
            var hiddenSheetNames   = new Dictionary<int, string>(); // index -> sheet name

            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet ws = workbook.Worksheets[i];
                // Worksheet.IsVisible is true for visible sheets; false for hidden.
                if (!ws.IsVisible)
                {
                    hiddenSheetIndices.Add(i);
                    hiddenSheetNames[i] = ws.Name;
                }
            }

            // Collect named ranges that belong to hidden sheets (local or global with sheet index)
            var hiddenNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase); // name -> owner sheet name
            NameCollection allNames = workbook.Worksheets.Names;
            foreach (Name name in allNames)
            {
                int sheetIdx = name.SheetIndex; // 0 = global, otherwise 1‑based sheet index
                if (sheetIdx > 0)
                {
                    int zeroBasedIdx = sheetIdx - 1;
                    if (hiddenSheetIndices.Contains(zeroBasedIdx))
                    {
                        hiddenNames[name.Text] = hiddenSheetNames[zeroBasedIdx];
                    }
                }
            }

            Console.WriteLine($"Found {hiddenNames.Count} named ranges defined in hidden worksheets.");

            // -----------------------------------------------------------------
            // 3. Scan all formulas for references to those hidden names
            // -----------------------------------------------------------------
            var findings = new List<FormulaFinding>();

            try
            {
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    Cells cells = ws.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (cell.IsFormula)
                        {
                            string formula = cell.Formula;
                            foreach (var hiddenName in hiddenNames.Keys)
                            {
                                if (FormulaReferencesName(formula, hiddenName))
                                {
                                    findings.Add(new FormulaFinding
                                    {
                                        SheetName      = ws.Name,
                                        CellName       = cell.Name,
                                        Formula        = formula,
                                        ReferencedName = hiddenName,
                                        NameOwnerSheet = hiddenNames[hiddenName]
                                    });
                                    // Avoid duplicate entries for the same cell
                                    break;
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while scanning formulas: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Output findings and generate remediation plan
            // -----------------------------------------------------------------
            var reportBuilder = new StringBuilder();

            reportBuilder.AppendLine("=== Hidden Named Range Reference Analysis ===");
            reportBuilder.AppendLine($"Workbook: {Path.GetFileName(workbookPath)}");
            reportBuilder.AppendLine($"Date: {DateTime.Now}");
            reportBuilder.AppendLine();

            if (findings.Count == 0)
            {
                reportBuilder.AppendLine("No formulas reference named ranges defined in hidden worksheets.");
            }
            else
            {
                reportBuilder.AppendLine($"Found {findings.Count} formula(s) referencing hidden named ranges:");
                reportBuilder.AppendLine();

                int idx = 1;
                foreach (var f in findings)
                {
                    reportBuilder.AppendLine($"{idx}. Sheet: {f.SheetName}, Cell: {f.CellName}");
                    reportBuilder.AppendLine($"   Formula: {f.Formula}");
                    reportBuilder.AppendLine($"   References hidden name: '{f.ReferencedName}' (defined in hidden sheet '{f.NameOwnerSheet}')");
                    reportBuilder.AppendLine();
                    idx++;
                }

                reportBuilder.AppendLine("--- Remediation Plan ---");
                reportBuilder.AppendLine();

                foreach (var f in findings)
                {
                    reportBuilder.AppendLine($"Formula in {f.SheetName}!{f.CellName} references hidden name '{f.ReferencedName}'.");
                    reportBuilder.AppendLine("Recommended actions:");
                    reportBuilder.AppendLine("  1. Unhide the worksheet that defines the named range:");
                    reportBuilder.AppendLine($"       Worksheet: {f.NameOwnerSheet}");
                    reportBuilder.AppendLine("     - In Aspose.Cells: ws.IsVisible = true;");
                    reportBuilder.AppendLine("  2. If the hidden sheet must stay hidden, relocate the named range to a visible sheet:");
                    reportBuilder.AppendLine("       - Create a new name on a visible sheet with the same definition.");
                    reportBuilder.AppendLine("       - Update the formula to reference the new name.");
                    reportBuilder.AppendLine("  3. Replace the named range reference with its explicit address:");
                    string explicitAddress = ResolveNameToAddress(workbook, f.ReferencedName);
                    if (!string.IsNullOrEmpty(explicitAddress))
                    {
                        reportBuilder.AppendLine($"       - Example replacement: =SUM({explicitAddress})");
                    }
                    else
                    {
                        reportBuilder.AppendLine("       - Unable to resolve the named range to an address (may be external or invalid).");
                    }
                    reportBuilder.AppendLine();
                }
            }

            // Write report to console
            Console.WriteLine(reportBuilder.ToString());

            // Also write to a file
            string reportPath = "remediation_plan.txt";
            try
            {
                File.WriteAllText(reportPath, reportBuilder.ToString());
                Console.WriteLine($"Remediation plan saved to '{reportPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write remediation plan file: {ex.Message}");
            }
        }

        /// <summary>
        /// Determines whether a formula string references a given named range.
        /// Uses simple word‑boundary logic to avoid false positives (e.g., "MyName" vs "MyNameRange").
        /// </summary>
        private static bool FormulaReferencesName(string formula, string name)
        {
            if (string.IsNullOrEmpty(formula) || string.IsNullOrEmpty(name))
                return false;

            // Formulas start with '=', remove it for easier parsing
            string trimmed = formula.StartsWith("=") ? formula.Substring(1) : formula;

            // Split on typical delimiters used in formulas
            char[] delimiters = { '+', '-', '*', '/', '^', '&', ',', '(', ')', ':', ' ', '\t', '\n', '\r' };
            string[] tokens = trimmed.Split(delimiters, StringSplitOptions.RemoveEmptyEntries);

            foreach (string token in tokens)
            {
                if (string.Equals(token, name, StringComparison.OrdinalIgnoreCase))
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Resolves a named range to its absolute address (e.g., Sheet1!$A$1:$B$5).
        /// Returns empty string if the name cannot be resolved.
        /// </summary>
        private static string ResolveNameToAddress(Workbook workbook, string nameText)
        {
            // Search all names (global and local) and return the first match with a valid RefersTo
            foreach (Name name in workbook.Worksheets.Names)
            {
                if (string.Equals(name.Text, nameText, StringComparison.OrdinalIgnoreCase) &&
                    !string.IsNullOrEmpty(name.RefersTo))
                {
                    return name.RefersTo;
                }
            }

            return string.Empty;
        }

        /// <summary>
        /// Simple DTO to hold information about a formula that references a hidden name.
        /// </summary>
        private class FormulaFinding
        {
            public string SheetName      { get; set; } = string.Empty;
            public string CellName       { get; set; } = string.Empty;
            public string Formula        { get; set; } = string.Empty;
            public string ReferencedName { get; set; } = string.Empty;
            public string NameOwnerSheet { get; set; } = string.Empty;
        }
    }
}