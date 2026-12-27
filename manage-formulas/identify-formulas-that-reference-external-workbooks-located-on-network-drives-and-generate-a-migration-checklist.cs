using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace ExternalFormulaMigration
{
    class Program
    {
        // Entry point
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExternalFormulaMigration <input-workbook-path> [output-folder]");
                return;
            }

            string inputPath = args[0];
            string outputFolder = args.Length > 1 ? args[1] : Path.GetDirectoryName(inputPath);
            string checklistPath = Path.Combine(outputFolder, "MigrationChecklist.txt");

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                List<ExternalFormulaInfo> externalFormulas = FindExternalFormulas(workbook);

                // Write the checklist
                WriteChecklist(checklistPath, inputPath, externalFormulas);

                Console.WriteLine($"Analysis complete. Checklist written to \"{checklistPath}\".");
                if (externalFormulas.Count == 0)
                {
                    Console.WriteLine("No external workbook references were found.");
                }
                else
                {
                    Console.WriteLine($"{externalFormulas.Count} external reference(s) detected.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Represents a detected external formula
        private class ExternalFormulaInfo
        {
            public string WorksheetName { get; set; }
            public string CellName { get; set; }
            public string Formula { get; set; }
            public string ExternalPath { get; set; }
        }

        // Scan all worksheets/cells for external references
        private static List<ExternalFormulaInfo> FindExternalFormulas(Workbook workbook)
        {
            var results = new List<ExternalFormulaInfo>();

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Enumerate all cells that actually contain data/formulas
                foreach (Cell cell in cells)
                {
                    string formula = cell.Formula;
                    if (string.IsNullOrEmpty(formula))
                        continue;

                    if (IsExternalFormula(formula, out string externalPath))
                    {
                        results.Add(new ExternalFormulaInfo
                        {
                            WorksheetName = sheet.Name,
                            CellName = cell.Name,
                            Formula = formula,
                            ExternalPath = externalPath
                        });
                    }
                }
            }

            return results;
        }

        // Determines whether a formula references an external workbook on a network drive.
        // Returns true and extracts the UNC path if possible.
        private static bool IsExternalFormula(string formula, out string externalPath)
        {
            externalPath = string.Empty;

            // Typical external reference pattern:
            // ='\\Server\Share\Folder\[Workbook.xlsx]Sheet1'!A1
            // or ='C:\Folder\[Workbook.xlsx]Sheet1'!A1 (mapped drive)
            // We'll look for a pair of brackets [] (workbook name) and a preceding UNC or drive path.

            // Quick filter: must contain '[' and ']' and a '!' (sheet reference)
            if (!formula.Contains("[") || !formula.Contains("]") || !formula.Contains("!"))
                return false;

            // Use regex to capture the path inside single quotes before the opening bracket
            // Pattern: '([^']*\\\[[^\]]+\][^\']*)'
            // This captures everything between the outer single quotes.
            var match = Regex.Match(formula, @"'([^']*\\\[[^\]]+\][^']*)'");
            if (match.Success)
            {
                string fullRef = match.Groups[1].Value; // e.g. \\Server\Share\Folder\[Workbook.xlsx]Sheet1
                // Extract the part before the opening '[' which should be the path
                int bracketIndex = fullRef.IndexOf('[');
                if (bracketIndex > 0)
                {
                    externalPath = fullRef.Substring(0, bracketIndex);
                    // Normalize UNC prefix if missing leading backslashes
                    if (!externalPath.StartsWith(@"\\") && !externalPath.StartsWith(@"//"))
                    {
                        // Might be a mapped drive like C:\Folder\
                        externalPath = externalPath.TrimEnd('\\');
                    }
                    return true;
                }
            }

            // Fallback: look for a UNC pattern anywhere in the formula
            if (formula.Contains(@"\\"))
            {
                // Extract the UNC part up to the first ']'
                int start = formula.IndexOf(@"\\", StringComparison.Ordinal);
                int end = formula.IndexOf(']', start);
                if (end > start)
                {
                    externalPath = formula.Substring(start, end - start);
                    return true;
                }
            }

            return false;
        }

        // Generates a human‑readable checklist file
        private static void WriteChecklist(string filePath, string sourceWorkbook, List<ExternalFormulaInfo> formulas)
        {
            using (var writer = new StreamWriter(filePath, false, Encoding.UTF8))
            {
                writer.WriteLine("=== External Workbook Reference Migration Checklist ===");
                writer.WriteLine($"Source workbook : {sourceWorkbook}");
                writer.WriteLine($"Generated on    : {DateTime.Now}");
                writer.WriteLine();

                if (formulas.Count == 0)
                {
                    writer.WriteLine("No external references were detected. No migration actions required.");
                    return;
                }

                writer.WriteLine($"Total external references found: {formulas.Count}");
                writer.WriteLine();

                int index = 1;
                foreach (var info in formulas)
                {
                    writer.WriteLine($"--- Reference #{index} ---");
                    writer.WriteLine($"Worksheet      : {info.WorksheetName}");
                    writer.WriteLine($"Cell           : {info.CellName}");
                    writer.WriteLine($"Current Formula: {info.Formula}");
                    writer.WriteLine($"External Path  : {info.ExternalPath}");
                    writer.WriteLine();
                    writer.WriteLine("Migration Steps:");
                    writer.WriteLine("1. Verify that the external workbook is still accessible on the network location.");
                    writer.WriteLine("2. Copy the external workbook to a location that will be part of the migrated environment (e.g., a shared folder or cloud storage).");
                    writer.WriteLine("3. Update the formula to point to the new location:");
                    writer.WriteLine("   - If the workbook will be placed in the same folder as the current workbook, you can use a relative reference:");
                    writer.WriteLine("     Example: =[Workbook.xlsx]Sheet1!A1");
                    writer.WriteLine("   - If a different folder is used, replace the UNC path with the new absolute or relative path.");
                    writer.WriteLine("4. Re‑calculate the workbook to ensure the formula resolves correctly:");
                    writer.WriteLine("   - Open the workbook in Excel and press F9, or programmatically call workbook.CalculateFormula();");
                    writer.WriteLine("5. Test the updated workbook in the target environment to confirm that all external data is correctly linked.");
                    writer.WriteLine("6. Document the new location and any required access permissions for future maintenance.");
                    writer.WriteLine();

                    index++;
                }

                writer.WriteLine("=== End of Checklist ===");
            }
        }
    }
}