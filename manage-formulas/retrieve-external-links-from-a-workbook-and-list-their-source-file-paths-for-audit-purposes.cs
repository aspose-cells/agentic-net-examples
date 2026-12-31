using System;
using Aspose.Cells;

namespace ExternalLinksAudit
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage: ExternalLinksAudit.exe <path-to-workbook>
        /// The program loads the specified workbook, extracts all external links,
        /// and prints their source file paths (DataSource) to the console.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: ExternalLinksAudit.exe <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    // Access the collection of external links in the workbook
                    ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;

                    Console.WriteLine($"Workbook: {workbookPath}");
                    Console.WriteLine($"Total external links found: {externalLinks.Count}");

                    if (externalLinks.Count == 0)
                    {
                        Console.WriteLine("No external links are present in this workbook.");
                    }
                    else
                    {
                        // Iterate through each external link and display its source file path
                        for (int i = 0; i < externalLinks.Count; i++)
                        {
                            ExternalLink link = externalLinks[i];

                            // The DataSource property holds the external file reference (e.g., "C:\\Data\\source.xlsx")
                            string dataSource = link.DataSource;

                            // Some external links may also expose the external file name via ExternalFileName (if needed)
                            // string externalFileName = link.ExternalFileName; // Uncomment if required and available

                            Console.WriteLine($"Link #{i + 1}:");
                            Console.WriteLine($"  DataSource   : {dataSource}");
                            // Console.WriteLine($"  FileName     : {externalFileName}");
                        }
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