// Title: C# batch program to update external link paths in Excel workbooks using Aspose.Cells and recalculate formulas
// Common Searches: How to replace external workbook references in many Excel files with Aspose.Cells C# | C# code for changing DataSource paths of ExternalLinkCollection items in a folder of .xlsx files | Batch update Excel external links using a CSV mapping file with Aspose.Cells .NET | Recalculate formulas after modifying external link locations in Aspose.Cells workbooks | Process all workbooks in a directory to modify external link DataSource values programmatically
// Tags: Aspose.Cells external link path replacement | C# batch update Excel external references | ExternalLinkCollection DataSource modification | CSV driven external link mapping Aspose.Cells | Recalculate formulas after external link change | Process multiple workbooks folder Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkBatchUpdater
{
    // The sample iterates through every Excel file in a given input folder, optionally reads a CSV that maps old external link paths to new ones, and updates each workbook's ExternalLinkCollection DataSource values using Aspose.Cells. After any changes, it recalculates all formulas and saves the workbook to an output folder, copying unchanged files unchanged. This enables bulk relocation of external data sources across .xlsx, .xls, and .xlsm files.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: ExternalLinkBatchUpdater.exe <inputFolder> <outputFolder> [mappingCsv]");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];
            string mappingCsv = args.Length >= 3 ? args[2] : null;

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder '{outputFolder}': {ex.Message}");
                    return;
                }
            }

            // Load mapping if provided
            var pathMapping = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (!string.IsNullOrEmpty(mappingCsv) && File.Exists(mappingCsv))
            {
                try
                {
                    foreach (var line in File.ReadAllLines(mappingCsv))
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        var parts = line.Split(new[] { ',' }, 2);
                        if (parts.Length == 2)
                        {
                            string oldPath = parts[0].Trim();
                            string newPath = parts[1].Trim();
                            if (!string.IsNullOrEmpty(oldPath) && !string.IsNullOrEmpty(newPath))
                            {
                                pathMapping[oldPath] = newPath;
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error reading mapping CSV '{mappingCsv}': {ex.Message}");
                    return;
                }
            }

            // Fallback base path replacement (customize as needed)
            const string oldBasePath = @"C:\OldExternalFiles";
            const string newBasePath = @"D:\NewExternalFiles";

            // Process each workbook file in the input folder
            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            foreach (var filePath in workbookFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm")
                {
                    // Skip non‑Excel files
                    continue;
                }

                Console.WriteLine($"Processing workbook: {Path.GetFileName(filePath)}");
                try
                {
                    // Load the workbook
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        bool anyLinkUpdated = false;

                        // Access external links collection
                        ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;
                        for (int i = 0; i < externalLinks.Count; i++)
                        {
                            ExternalLink link = externalLinks[i];
                            string originalSource = link.DataSource; // e.g., "C:\OldExternalFiles\Source.xlsx"

                            string updatedSource = GetUpdatedSource(originalSource, pathMapping, oldBasePath, newBasePath);
                            if (!string.Equals(originalSource, updatedSource, StringComparison.OrdinalIgnoreCase))
                            {
                                Console.WriteLine($"  Updating link #{i + 1}:");
                                Console.WriteLine($"    Old: {originalSource}");
                                Console.WriteLine($"    New: {updatedSource}");

                                link.DataSource = updatedSource;
                                anyLinkUpdated = true;
                            }
                        }

                        if (anyLinkUpdated)
                        {
                            // Re‑calculate formulas so that values reflect the new external data
                            workbook.CalculateFormula();

                            // Save to output folder preserving original file name
                            string outputPath = Path.Combine(outputFolder, Path.GetFileName(filePath));
                            workbook.Save(outputPath);
                            Console.WriteLine($"  Saved updated workbook to: {outputPath}");
                        }
                        else
                        {
                            Console.WriteLine("  No external links required updating. Workbook copied unchanged.");
                            // Still copy the original file to the output folder for completeness
                            string outputPath = Path.Combine(outputFolder, Path.GetFileName(filePath));
                            File.Copy(filePath, outputPath, overwrite: true);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        /// <summary>
        /// Determines the new external data source path.
        /// </summary>
        /// <param name="original">Original DataSource string.</param>
        /// <param name="mapping">Explicit mapping dictionary (oldPath → newPath).</param>
        /// <param name="oldBase">Fallback old base folder to replace.</param>
        /// <param name="newBase">Fallback new base folder.</param>
        /// <returns>Updated path if a change is required; otherwise the original value.</returns>
        private static string GetUpdatedSource(string original, Dictionary<string, string> mapping, string oldBase, string newBase)
        {
            if (string.IsNullOrEmpty(original))
                return original;

            // Direct mapping takes precedence
            if (mapping.TryGetValue(original, out string mapped))
                return mapped;

            // If the original contains the old base folder, replace it
            if (!string.IsNullOrEmpty(oldBase) && original.IndexOf(oldBase, StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return original.Replace(oldBase, newBase, StringComparison.OrdinalIgnoreCase);
            }

            // No change required
            return original;
        }
    }
}
