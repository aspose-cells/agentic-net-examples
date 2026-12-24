using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceExternalLinksWithRelativePaths
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        /// 1. Path to the source workbook (absolute or relative).
        /// 2. Path where the modified workbook will be saved.
        /// If arguments are missing, default files in the current directory are used.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Resolve input and output paths
                string inputPath = args.Length > 0 ? args[0] : "source.xlsx";
                string outputPath = args.Length > 1 ? args[1] : "source_portable.xlsx";

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // The directory of the workbook – used as a base for relative paths
                string workbookDirectory = Path.GetDirectoryName(Path.GetFullPath(inputPath)) ?? string.Empty;

                // Process each external link in the workbook
                ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;
                if (externalLinks.Count == 0)
                {
                    Console.WriteLine("No external links found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Found {externalLinks.Count} external link(s). Converting to relative paths...");

                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        ExternalLink link = externalLinks[i];
                        string originalDataSource = link.DataSource;

                        // If the data source is an absolute path, convert it to a relative one.
                        // We keep only the file name (relative to the workbook location).
                        if (Path.IsPathRooted(originalDataSource))
                        {
                            string relativePath = Path.GetFileName(originalDataSource);
                            link.DataSource = relativePath;
                            Console.WriteLine($"Link {i}: \"{originalDataSource}\" -> \"{relativePath}\"");
                        }
                        else
                        {
                            // Already relative – just output for information.
                            Console.WriteLine($"Link {i}: already relative (\"{originalDataSource}\")");
                        }
                    }

                    // Clear the AbsolutePath property so that Aspose.Cells does not prepend an old absolute base.
                    workbook.AbsolutePath = string.Empty;
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with relative external links to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}