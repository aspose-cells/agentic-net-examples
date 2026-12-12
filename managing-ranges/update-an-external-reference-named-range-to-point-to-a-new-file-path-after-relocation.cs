// Title: How to update external linked named ranges to a new file path with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells change external link datasource for all linked workbooks | Update named range RefersTo that points to external file after moving the source file using Aspose.Cells | Replace external file path in Excel workbook external links and named ranges with Aspose.Cells | Aspose.Cells .NET update external references in workbook after relocating source file | Programmatically modify external link DataSource and named range reference in Excel using C#
// Tags: Aspose.Cells external link source update | C# external named range RefersTo adjustment | Excel workbook external path replacement Aspose.Cells | manage ExternalLinkCollection with Aspose.Cells | update RefersTo property for external references C#

using System;
using System.IO;
using Aspose.Cells;

namespace UpdateExternalReference
{
    // The sample program validates input arguments, loads a workbook, updates each external link's DataSource to a new file path, scans all named ranges for bracketed external references, replaces the old file name while preserving sheet references, and saves the modified workbook with an '_updated' suffix.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: UpdateExternalReference.exe <workbookPath> <newExternalFilePath>");
                return;
            }

            string workbookPath = args[0];
            string newExternalPath = args[1];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(newExternalPath))
            {
                Console.WriteLine($"Warning: New external file '{newExternalPath}' does not exist. The path will still be written to the workbook.");
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    // ------------------------------------------------------------
                    // 1. Update all external links in the workbook
                    // ------------------------------------------------------------
                    ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;
                    if (externalLinks != null && externalLinks.Count > 0)
                    {
                        Console.WriteLine($"Found {externalLinks.Count} external link(s). Updating their DataSource...");

                        for (int i = 0; i < externalLinks.Count; i++)
                        {
                            ExternalLink link = externalLinks[i];
                            Console.WriteLine($"  Original link [{i}]: {link.DataSource}");
                            link.DataSource = newExternalPath;
                            Console.WriteLine($"  Updated link [{i}]: {link.DataSource}");
                        }
                    }
                    else
                    {
                        Console.WriteLine("No external links were found in the workbook.");
                    }

                    // ------------------------------------------------------------
                    // 2. Update named ranges that reference the external file
                    // ------------------------------------------------------------
                    Console.WriteLine("Scanning named ranges for external references...");
                    foreach (Name namedRange in workbook.Worksheets.Names)
                    {
                        // A typical external reference contains '[' and ']'
                        if (!string.IsNullOrEmpty(namedRange.RefersTo) && namedRange.RefersTo.Contains("[") && namedRange.RefersTo.Contains("]"))
                        {
                            // Extract the old file name inside the brackets
                            int startBracket = namedRange.RefersTo.IndexOf('[');
                            int endBracket = namedRange.RefersTo.IndexOf(']');
                            if (startBracket >= 0 && endBracket > startBracket)
                            {
                                string oldFileName = namedRange.RefersTo.Substring(startBracket + 1, endBracket - startBracket - 1);
                                string newFileName = Path.GetFileName(newExternalPath);

                                // Replace only the file name part, keep any sheet reference intact
                                string updatedRefersTo = namedRange.RefersTo.Replace(oldFileName, newFileName);

                                Console.WriteLine($"  Updating named range '{namedRange.Text}':");
                                Console.WriteLine($"    Old RefersTo: {namedRange.RefersTo}");
                                Console.WriteLine($"    New RefersTo: {updatedRefersTo}");

                                namedRange.RefersTo = updatedRefersTo;
                            }
                        }
                    }

                    // ------------------------------------------------------------
                    // 3. Save the modified workbook
                    // ------------------------------------------------------------
                    string outputDirectory = Path.GetDirectoryName(workbookPath);
                    string outputFileName = Path.GetFileNameWithoutExtension(workbookPath) + "_updated" + Path.GetExtension(workbookPath);
                    string outputPath = Path.Combine(outputDirectory, outputFileName);

                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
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
