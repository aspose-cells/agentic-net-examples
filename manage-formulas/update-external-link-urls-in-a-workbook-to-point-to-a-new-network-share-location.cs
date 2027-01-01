using System;
using System.IO;
using Aspose.Cells;

namespace UpdateExternalLinks
{
    class Program
    {
        /// <summary>
        /// Updates all external link URLs in a workbook so that they point to a new network share location.
        /// Usage:
        ///   UpdateExternalLinks.exe <inputWorkbookPath> <newNetworkSharePath>
        /// Example:
        ///   UpdateExternalLinks.exe C:\Docs\Report.xlsx \\NewServer\SharedFolder
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: UpdateExternalLinks.exe <inputWorkbookPath> <newNetworkSharePath>");
                return;
            }

            string inputWorkbookPath = args[0];
            string newNetworkShare = args[1];

            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
                return;
            }

            if (string.IsNullOrWhiteSpace(newNetworkShare))
            {
                Console.WriteLine("Error: New network share path is empty.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);
                Console.WriteLine($"Loaded workbook: {inputWorkbookPath}");

                // Access the collection of external links
                ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;

                if (externalLinks == null || externalLinks.Count == 0)
                {
                    Console.WriteLine("No external links found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Found {externalLinks.Count} external link(s). Updating...");

                    foreach (ExternalLink link in externalLinks)
                    {
                        // Original data source (could be a file path or URL)
                        string oldDataSource = link.DataSource ?? string.Empty;

                        // Extract only the file name part (if any)
                        string fileName = Path.GetFileName(oldDataSource);

                        // Build the new data source path using the supplied network share
                        string newDataSource = Path.Combine(newNetworkShare, fileName);

                        // Update the link
                        link.DataSource = newDataSource;

                        Console.WriteLine($"Updated link: '{oldDataSource}' => '{newDataSource}'");
                    }
                }

                // Determine output file name
                string directory = Path.GetDirectoryName(inputWorkbookPath) ?? Environment.CurrentDirectory;
                string outputFileName = "updated_" + Path.GetFileName(inputWorkbookPath);
                string outputPath = Path.Combine(directory, outputFileName);

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated links: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}