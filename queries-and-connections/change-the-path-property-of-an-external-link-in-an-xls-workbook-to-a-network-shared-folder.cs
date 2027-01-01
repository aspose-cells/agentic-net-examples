// Title: Change the DataSource of external links to a UNC network share in an XLS workbook with Aspose.Cells for .NET
// Common Searches: aspnet change external link DataSource to UNC path in existing XLS workbook | update external links to network share using Aspose.Cells C# | set external link path to \\Server\Folder\file.xlsx in Excel file via Aspose.Cells | modify external link source location in XLS file programmatically with Aspose.Cells | how to replace external link paths with UNC in a legacy XLS using Aspose.Cells .NET
// Tags: Aspose.Cells external link DataSource update | UNC path for Excel external links C# | modify external links collection XLS workbook | XlsSaveOptions preserve format Aspose.Cells | programmatic external link path change .NET

using System;
using System.IO;
using Aspose.Cells;

namespace ChangeExternalLinkPath
{
    // The example loads an existing XLS workbook, accesses its Worksheets.ExternalLinks collection, iterates through each ExternalLink, replaces the DataSource property with a new UNC network share path, and saves the workbook back to XLS format using XlsSaveOptions to retain the original file type.
    class Program
    {
        static void Main(string[] args)
        {
            // Input XLS workbook (must exist)
            string inputFile = "input.xls";

            // Output workbook after modification
            string outputFile = "output.xls";

            // New network shared folder path for the external link (UNC format)
            // Example: \\ServerName\SharedFolder\ExternalFile.xlsx
            string newExternalPath = @"\\MyServer\SharedFolder\external.xlsx";

            // Validate input file existence
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Access the collection of external links
                ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;

                if (externalLinks == null || externalLinks.Count == 0)
                {
                    Console.WriteLine("No external links found in the workbook.");
                }
                else
                {
                    // Iterate through each external link and update its DataSource (path)
                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        ExternalLink link = externalLinks[i];
                        Console.WriteLine($"Original external link [{i}]: {link.DataSource}");

                        // Update the path to the network shared folder
                        link.DataSource = newExternalPath;

                        Console.WriteLine($"Updated external link [{i}]: {link.DataSource}");
                    }
                }

                // Save the workbook using XlsSaveOptions to preserve XLS format
                XlsSaveOptions saveOptions = new XlsSaveOptions();
                workbook.Save(outputFile, saveOptions);

                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\" with updated external link paths.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
