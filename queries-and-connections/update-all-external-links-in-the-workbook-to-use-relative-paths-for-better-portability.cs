// Title: Convert absolute external link paths to relative paths in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert absolute external link to relative path in Excel workbook | How to make Excel workbook portable by updating external links with Aspose.Cells | Programmatically change ExternalLink.DataSource to relative path using Aspose.Cells .NET | C# example for updating external links to relative paths in an Excel file | Using Path.GetRelativePath with Aspose.Cells to adjust external link paths
// Tags: Aspose.Cells external link DataSource update | C# relative path calculation for Excel links | Excel workbook portability using relative external links | Workbook.FileName usage for external link processing | Path.GetRelativePath integration with Aspose.Cells | programmatic external link path conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace UpdateExternalLinksToRelativePath
{
    // The sample loads an Excel workbook with Aspose.Cells, sets Workbook.FileName, computes each ExternalLink's relative path using Path.GetRelativePath, updates the DataSource property, and saves the workbook, enabling portable workbooks with relative external link references.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: UpdateExternalLinksToRelativePath <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Ensure the FileName property is set – required for external link handling
                workbook.FileName = inputPath;

                // Base directory of the workbook – used to compute relative paths
                string workbookDirectory = Path.GetDirectoryName(Path.GetFullPath(inputPath));
                if (string.IsNullOrEmpty(workbookDirectory))
                {
                    workbookDirectory = Directory.GetCurrentDirectory();
                }

                // Iterate over all external links in the workbook
                foreach (ExternalLink link in workbook.Worksheets.ExternalLinks)
                {
                    // The DataSource property holds the path to the external file
                    string originalDataSource = link.DataSource;

                    if (string.IsNullOrEmpty(originalDataSource))
                    {
                        Console.WriteLine("Warning: Encountered an external link with an empty DataSource.");
                        continue;
                    }

                    // If the path is already relative, leave it unchanged
                    if (!Path.IsPathRooted(originalDataSource))
                    {
                        Console.WriteLine($"Info: Link already relative – \"{originalDataSource}\"");
                        continue;
                    }

                    // Compute the relative path from the workbook's directory to the external file
                    string relativePath = Path.GetRelativePath(workbookDirectory, originalDataSource);

                    // Update the external link to use the relative path
                    link.DataSource = relativePath;

                    Console.WriteLine($"Updated external link:");
                    Console.WriteLine($"  Original : {originalDataSource}");
                    Console.WriteLine($"  Relative : {relativePath}");
                }

                // Save the workbook (overwrite or to a new file)
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
