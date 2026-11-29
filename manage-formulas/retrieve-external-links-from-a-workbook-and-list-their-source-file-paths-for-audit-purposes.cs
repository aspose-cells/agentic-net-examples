// Title: Extract and list external link source paths from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# enumerate external links in an Excel file with Aspose.Cells | Aspose.Cells .NET retrieve DataSource of external references in a workbook | list source file paths of external links in Excel using Aspose.Cells API | audit external link collection in a .xlsx workbook with C# Aspose.Cells | extract external link URLs from an Excel workbook programmatically in .NET
// Tags: Aspose.Cells Worksheets.ExternalLinks | ExternalLink DataSource extraction | C# audit Excel external references | list external link source paths .NET | retrieve external link collection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkAudit
{
    // The sample validates a workbook path, loads the file with Aspose.Cells, accesses the Worksheets.ExternalLinks collection, and iterates through each ExternalLink to output its DataSource (the source file path or URL), handling cases with no links or errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExternalLinkAudit <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    // Access the collection of external links in the workbook
                    ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;

                    Console.WriteLine($"Workbook: {Path.GetFullPath(workbookPath)}");
                    Console.WriteLine($"Number of external links found: {externalLinks.Count}");

                    // Iterate through each external link and display its source file path
                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        ExternalLink link = externalLinks[i];

                        // The DataSource property holds the source file path (or URL) of the external link
                        string sourcePath = link.DataSource ?? "(null)";

                        Console.WriteLine($"External Link #{i + 1}: {sourcePath}");
                    }

                    if (externalLinks.Count == 0)
                    {
                        Console.WriteLine("No external links were found in this workbook.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
