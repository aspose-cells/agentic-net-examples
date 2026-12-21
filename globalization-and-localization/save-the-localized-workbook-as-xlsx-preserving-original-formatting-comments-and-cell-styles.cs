// Title: Save a localized Excel workbook as XLSX while preserving formatting, comments, and cell styles with Aspose.Cells for .NET
// Common Searches: how to save a localized Excel workbook as xlsx preserving formatting and comments using Aspose.Cells in C# | Aspose.Cells .NET retain cell styles when converting workbook to xlsx | export Excel file with culture‑specific number formats to xlsx using Aspose.Cells | C# convert a localized workbook to xlsx while keeping all comments intact | preserve original Excel formatting during xlsx export with Aspose.Cells
// Tags: save localized workbook as xlsx Aspose.Cells .NET | preserve original formatting during xlsx export Aspose.Cells | retain cell comments when converting to xlsx Aspose.Cells | maintain culture‑specific number formats Aspose.Cells | keep cell styles during workbook conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace SaveLocalizedWorkbook
{
    // The example loads a source workbook (any supported format) with Aspose.Cells, then saves it as an XLSX file using SaveFormat.Xlsx. The default save operation automatically retains all original formatting, comments, cell styles, and any culture‑specific settings, providing a straightforward way to export localized Excel workbooks without loss of visual or data fidelity.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: SaveLocalizedWorkbook <sourceWorkbookPath> <destinationXlsxPath>");
                return;
            }

            string sourcePath = args[0];
            string destinationPath = args[1];

            // Verify source file exists
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file not found: {sourcePath}");
                return;
            }

            try
            {
                // Load the source workbook. Aspose.Cells automatically detects the format.
                Workbook workbook = new Workbook(sourcePath);

                // Optional: ensure any locale‑specific settings are respected.
                // For example, if the source workbook uses a different culture for dates/numbers,
                // the workbook will retain those settings when saved.

                // Save as XLSX preserving all formatting, comments, and styles.
                // The default Save method retains everything; no extra options are required.
                workbook.Save(destinationPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook successfully saved to: {destinationPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
