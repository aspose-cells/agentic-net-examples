// Title: Read the formula from cell E10 and write an audit log using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# read formula from a specific cell | how to log Excel cell formulas to a text file with Aspose.Cells | retrieve and audit formula in cell E10 using Aspose.Cells .NET | C# Aspose.Cells get cell formula and append to audit log | save workbook and extract formula string from E10 with Aspose.Cells
// Tags: read cell formula Aspose.Cells | audit formula log C# | write audit entry text file | load or create workbook Aspose.Cells | trigger workbook calculation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an existing workbook or creates a new one with a formula in cell E10, reads the formula string from that cell using Aspose.Cells for .NET, prints it to the console, appends an audit entry containing the formula to a text file, optionally recalculates the workbook, and disposes resources.
class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file to use.
        // If a path is supplied as the first argument, use it; otherwise, fall back to a default name.
        string workbookPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";

        try
        {
            Workbook workbook;

            if (File.Exists(workbookPath))
            {
                // Load the existing workbook.
                workbook = new Workbook(workbookPath);
            }
            else
            {
                // No existing file – create a new workbook with a known formula in E10.
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some cells that the formula can reference.
                sheet.Cells["A10"].PutValue(5);
                sheet.Cells["B10"].PutValue(10);

                // Set a formula in E10 (e.g., sum of A10 and B10).
                sheet.Cells["E10"].Formula = "=A10+B10";

                // Save the workbook so that subsequent runs can load it.
                workbook.Save(workbookPath);
                Console.WriteLine($"Created sample workbook at '{Path.GetFullPath(workbookPath)}'.");
            }

            // Access the first worksheet (adjust if you need a specific sheet).
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve the formula string from cell E10.
            Cell e10Cell = worksheet.Cells["E10"];
            string formula = e10Cell.Formula;

            // Log the formula to the console.
            Console.WriteLine($"Formula in cell E10: {formula}");

            // Additionally, write an audit entry to a text file.
            string auditLogPath = "AuditLog.txt";
            string auditEntry = $"{DateTime.UtcNow:u} - Workbook: {Path.GetFullPath(workbookPath)} - Cell E10 Formula: {formula}{Environment.NewLine}";
            File.AppendAllText(auditLogPath, auditEntry);

            // If you need the formula evaluated, trigger calculation.
            workbook.CalculateFormula();

            // Clean up resources.
            workbook.Dispose();
        }
        catch (Exception ex)
        {
            // Report any errors without swallowing them.
            Console.Error.WriteLine($"Error processing workbook '{workbookPath}': {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
