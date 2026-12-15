// Title: Generate a plain‑text report of hidden worksheets and external link DataSource paths from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells list hidden worksheets and external link paths in an Excel file | How to extract DataSource values of external links with Aspose.Cells .NET | Create a text file report of hidden sheets and external links using Aspose.Cells | Aspose.Cells command‑line tool to enumerate hidden worksheets and external links | Generate hidden worksheet and external link report from a workbook with Aspose.Cells C#
// Tags: Aspose.Cells hidden worksheet enumeration | Aspose.Cells external link DataSource extraction | C# generate plain text workbook report | Aspose.Cells command line report generation | Excel hidden sheets external links Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace HiddenExternalLinkReport
{
    // The sample program validates command‑line arguments, loads the specified Excel workbook with Aspose.Cells, collects the names of worksheets where IsVisible is false, enumerates each ExternalLink's DataSource path, and writes a plain‑text report that lists hidden worksheets and external link paths. It outputs the report to a user‑specified file (or a default name) and includes basic error handling.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the input Excel file (required).
        /// args[1] – path to the output report file (optional).
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: HiddenExternalLinkReport <inputWorkbookPath> [outputReportPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "HiddenExternalLinksReport.txt";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Collect hidden worksheets
                    var hiddenWorksheets = new System.Collections.Generic.List<string>();
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        // Worksheet.IsVisible property (bool)
                        if (!ws.IsVisible)
                        {
                            hiddenWorksheets.Add(ws.Name);
                        }
                    }

                    // Collect external link paths
                    var externalLinks = new System.Collections.Generic.List<string>();
                    ExternalLinkCollection extLinkColl = workbook.Worksheets.ExternalLinks;
                    foreach (ExternalLink extLink in extLinkColl)
                    {
                        // ExternalLink.DataSource property (string)
                        string dataSource = extLink.DataSource;
                        if (!string.IsNullOrEmpty(dataSource))
                        {
                            externalLinks.Add(dataSource);
                        }
                    }

                    // Write the report
                    using (StreamWriter writer = new StreamWriter(outputPath, false))
                    {
                        writer.WriteLine("=== Hidden External Link Report ===");
                        writer.WriteLine($"Generated on: {DateTime.Now}");
                        writer.WriteLine($"Source workbook: {Path.GetFullPath(inputPath)}");
                        writer.WriteLine();

                        // Hidden worksheets section
                        writer.WriteLine("Hidden Worksheets:");
                        if (hiddenWorksheets.Count == 0)
                        {
                            writer.WriteLine("  (none)");
                        }
                        else
                        {
                            foreach (string wsName in hiddenWorksheets)
                            {
                                writer.WriteLine($"  - {wsName}");
                            }
                        }
                        writer.WriteLine();

                        // External links section
                        writer.WriteLine("External Link Paths (DataSource):");
                        if (externalLinks.Count == 0)
                        {
                            writer.WriteLine("  (none)");
                        }
                        else
                        {
                            foreach (string linkPath in externalLinks)
                            {
                                writer.WriteLine($"  - {linkPath}");
                            }
                        }
                        writer.WriteLine();

                        writer.WriteLine("=== End of Report ===");
                    }

                    Console.WriteLine($"Report successfully written to \"{Path.GetFullPath(outputPath)}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
