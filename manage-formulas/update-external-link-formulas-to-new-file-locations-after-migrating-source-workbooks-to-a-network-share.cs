// Title: C# example for updating external link paths in an Excel workbook after moving source files to a network share with Aspose.Cells
// Common Searches: how to change external link datasource paths in an Excel file using Aspose.Cells C# | update Excel external links after moving source workbooks to a shared network folder in .NET | replace old base directory with new network share in Aspose.Cells external link collection | recalculate formulas after modifying external link locations with Aspose.Cells | C# command line tool to migrate Excel external link paths to a new server location
// Tags: update external link datasource Aspose.Cells | replace base path in Excel external links | recalculate workbook formulas after link change | migrate Excel external links to network share | Aspose.Cells external link collection handling

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace UpdateExternalLinks
{
    // The sample loads a target workbook, iterates through its ExternalLinkCollection, and replaces each link's DataSource that begins with the specified old base path with a new network‑share base path while preserving the relative segment. It normalizes path separators, ensures trailing separators, recalculates all formulas to reflect the new sources, and saves the workbook either in‑place or to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3 || args.Length > 4)
            {
                Console.WriteLine("Invalid arguments.");
                Console.WriteLine("Usage: UpdateExternalLinks.exe <targetWorkbookPath> <oldBasePath> <newBasePath> [outputWorkbookPath]");
                return;
            }

            string targetWorkbookPath = args[0];
            string oldBasePath = args[1];
            string newBasePath = args[2];
            string outputWorkbookPath = args.Length == 4 ? args[3] : targetWorkbookPath; // overwrite if not specified

            if (!File.Exists(targetWorkbookPath))
            {
                Console.WriteLine($"Error: Target workbook not found at '{targetWorkbookPath}'.");
                return;
            }

            // Ensure base paths end with directory separator for reliable replacement
            oldBasePath = EnsureTrailingSeparator(oldBasePath);
            newBasePath = EnsureTrailingSeparator(newBasePath);

            try
            {
                // Load the workbook that contains external links
                Workbook workbook = new Workbook(targetWorkbookPath);
                Console.WriteLine($"Loaded workbook: {targetWorkbookPath}");

                // Access external links collection
                ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;
                if (externalLinks == null || externalLinks.Count == 0)
                {
                    Console.WriteLine("No external links found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Found {externalLinks.Count} external link(s). Updating...");

                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        ExternalLink link = externalLinks[i];
                        string oldDataSource = link.DataSource;

                        if (string.IsNullOrEmpty(oldDataSource))
                        {
                            Console.WriteLine($"Link #{i} has an empty DataSource. Skipping.");
                            continue;
                        }

                        // Normalize path separators for comparison
                        string normalizedOld = oldDataSource.Replace('/', Path.DirectorySeparatorChar)
                                                            .Replace('\\', Path.DirectorySeparatorChar);

                        if (normalizedOld.StartsWith(oldBasePath, StringComparison.OrdinalIgnoreCase))
                        {
                            string relativePart = normalizedOld.Substring(oldBasePath.Length);
                            string newDataSource = Path.Combine(newBasePath, relativePart);
                            link.DataSource = newDataSource;
                            Console.WriteLine($"Link #{i} updated:");
                            Console.WriteLine($"  Old: {oldDataSource}");
                            Console.WriteLine($"  New: {newDataSource}");
                        }
                        else
                        {
                            Console.WriteLine($"Link #{i} does not match the old base path. No change.");
                        }
                    }

                    // Recalculate formulas so that values reflect the new sources
                    workbook.CalculateFormula();
                }

                // Save the workbook (overwrite or to a new file)
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved to: {outputWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Ensures the provided path ends with the system directory separator.
        /// </summary>
        private static string EnsureTrailingSeparator(string path)
        {
            if (string.IsNullOrEmpty(path))
                return path;

            if (!path.EndsWith(Path.DirectorySeparatorChar.ToString()))
                return path + Path.DirectorySeparatorChar;
            return path;
        }
    }
}
