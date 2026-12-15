// Title: C# program to validate and replace external link file paths in an Excel workbook using Aspose.Cells
// Common Searches: how to replace external link datasource in an Excel file with Aspose.Cells after checking file existence | Aspose.Cells C# update external links only when new source file is present | validate external link path before modifying workbook using Aspose.Cells .NET | C# check if external link file exists then set DataSource in Aspose.Cells workbook | prevent broken external links in Excel by verifying source file with Aspose.Cells
// Tags: Aspose.Cells external link datasource update | C# validate external file existence for Excel links | Excel workbook external link path verification Aspose.Cells | replace external link DataSource Aspose.Cells .NET | prevent broken external links Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkValidator
{
    // The utility accepts a workbook path, a new external file path, and an optional output path. It first confirms that both the workbook and the new external file exist, then loads the workbook with Aspose.Cells, sets its FileName and AbsolutePath, iterates through any ExternalLink objects, replaces each link's DataSource with the verified new path, recalculates formulas, and saves the workbook while handling errors and reporting status.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExternalLinkValidator <workbookPath> <newExternalPath> [outputWorkbookPath]");
                return;
            }

            string workbookPath = args[0];
            string newExternalPath = args[1];
            string outputPath = args.Length >= 3 ? args[2] : workbookPath;

            // Validate the workbook file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            // Validate the new external file exists before attempting to apply it
            if (!File.Exists(newExternalPath))
            {
                Console.WriteLine($"Error: New external file not found at '{newExternalPath}'. No changes will be applied.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    // Ensure the workbook knows its own filename (important for external link resolution)
                    workbook.FileName = Path.GetFileName(workbookPath);
                    workbook.AbsolutePath = Path.GetDirectoryName(Path.GetFullPath(workbookPath));

                    ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;

                    if (externalLinks.Count == 0)
                    {
                        Console.WriteLine("The workbook does not contain any external links. No changes needed.");
                    }
                    else
                    {
                        Console.WriteLine($"Workbook contains {externalLinks.Count} external link(s). Validating new path...");

                        // Iterate through each external link and update its DataSource if the file exists
                        for (int i = 0; i < externalLinks.Count; i++)
                        {
                            ExternalLink link = externalLinks[i];
                            Console.WriteLine($"Original External Link [{i}]: DataSource = '{link.DataSource}'");

                            // Since we already verified the new path exists, we can safely assign it
                            link.DataSource = newExternalPath;
                            Console.WriteLine($"Updated External Link [{i}] to new DataSource = '{link.DataSource}'");
                        }

                        // After updating external links, recalculate formulas so that any references are refreshed
                        workbook.CalculateFormula();

                        // Save the workbook (overwrite or to a new file)
                        workbook.Save(outputPath);
                        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
