// Title: Export Visible Named Ranges and Their Formulas to an Audit Worksheet Using Aspose.Cells for .NET (C#)
// Common Searches: how to generate an audit worksheet of named ranges using Aspose.Cells C# | C# code to list visible defined names and their formulas from an Excel file | export named ranges to a new sheet with Aspose.Cells .NET | save named range definitions to a separate worksheet in Aspose.Cells | Aspose.Cells extract RefersTo values of defined names for auditing
// Tags: export visible named ranges Aspose.Cells | audit worksheet for Excel defined names | retrieve RefersTo formulas C# | auto fit columns Aspose.Cells | create or replace worksheet by name Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace NamedRangesAuditor
{
    // The sample loads an existing Excel workbook, creates or clears a worksheet named "NamedRangesAudit", writes column headers, then iterates through all visible defined names, recording each name, its RefersTo string, and the formula (when the RefersTo starts with '=') into successive rows. Columns are auto‑fitted for readability and the workbook is saved as an XLSX file to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output workbook path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: NamedRangesAuditor <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file does not exist: {inputPath}");
                return;
            }

            try
            {
                ExportNamedRangesToAuditSheet(inputPath, outputPath);
                Console.WriteLine($"Audit sheet created successfully and saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="inputPath">Path to the source Excel file.</param>
        /// <param name="outputPath">Path where the audited workbook will be saved.</param>
        private static void ExportNamedRangesToAuditSheet(string inputPath, string outputPath)
        {
            try
            {
                // Load the source workbook
                Workbook workbook = new Workbook(inputPath);

                // Create (or replace) the audit worksheet
                const string auditSheetName = "NamedRangesAudit";
                Worksheet auditSheet = GetOrCreateAuditWorksheet(workbook, auditSheetName);

                // Write header row
                auditSheet.Cells["A1"].PutValue("Name");
                auditSheet.Cells["B1"].PutValue("Refers To");
                auditSheet.Cells["C1"].PutValue("Formula (if any)");

                // Start writing data from the second row (index 1)
                int currentRow = 1;

                // Iterate through all defined names in the workbook
                NameCollection names = workbook.Worksheets.Names;
                for (int i = 0; i < names.Count; i++)
                {
                    Name definedName = names[i];

                    // Skip hidden names
                    if (!definedName.IsVisible)
                        continue;

                    string nameText = definedName.Text;
                    string refersTo = definedName.RefersTo; // Includes leading '=' if it's a formula or range reference

                    // Treat any string starting with '=' as a formula for auditing purposes
                    string formula = refersTo.StartsWith("=") ? refersTo : string.Empty;

                    // Populate the audit sheet
                    auditSheet.Cells[currentRow, 0].PutValue(nameText);
                    auditSheet.Cells[currentRow, 1].PutValue(refersTo);
                    auditSheet.Cells[currentRow, 2].PutValue(formula);

                    currentRow++;
                }

                // If no names were found, leave a note below the header
                if (currentRow == 1)
                {
                    auditSheet.Cells[currentRow, 0].PutValue("No named ranges or formulas found.");
                }

                // Adjust column widths for readability
                auditSheet.AutoFitColumns();

                // Save the workbook to the specified output path
                workbook.Save(outputPath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                // Log and rethrow to be handled by the caller
                Console.WriteLine("Error during export: " + ex.Message);
                throw;
            }
        }

        /// <summary>
        /// Retrieves an existing audit worksheet or creates a new one.
        /// </summary>
        /// <param name="workbook">The workbook instance.</param>
        /// <param name="sheetName">Desired name for the audit worksheet.</param>
        /// <returns>The worksheet ready for data insertion.</returns>
        private static Worksheet GetOrCreateAuditWorksheet(Workbook workbook, string sheetName)
        {
            try
            {
                // Find existing worksheet by name (manual search to avoid overload issues)
                int existingIndex = -1;
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    if (workbook.Worksheets[i].Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        existingIndex = i;
                        break;
                    }
                }

                if (existingIndex != -1)
                {
                    // Clear existing content
                    Worksheet existingSheet = workbook.Worksheets[existingIndex];
                    existingSheet.Cells.Clear();
                    return existingSheet;
                }

                // Add a new worksheet and set its name
                int newIndex = workbook.Worksheets.Add();
                Worksheet newSheet = workbook.Worksheets[newIndex];
                newSheet.Name = sheetName;
                return newSheet;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error creating audit worksheet: " + ex.Message);
                throw;
            }
        }
    }
}
