// Title: How to audit and replace external link file paths in an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# code to list original external link paths in an Excel file with Aspose.Cells | replace external workbook reference with new file path using Aspose.Cells .NET | audit external links in a workbook and update DataSource property Aspose.Cells | log external link datasource before and after modification in C# Aspose.Cells | iterate ExternalLinkCollection to change linked workbook location Aspose.Cells
// Tags: external link datasource update Aspose.Cells | enumerate ExternalLinkCollection C# | track original and new link paths Aspose.Cells | replace linked workbook path .NET | log external link information Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkAudit
{
    // The sample creates an original external workbook, copies it to a modified version, builds a source workbook that references the original via an external link, then opens the source workbook, enumerates its ExternalLinkCollection, logs each link's original DataSource path, updates the DataSource to the new workbook path, and saves the audited workbook with the revised links.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths (adjust as needed for your environment)
            string workDir = Path.Combine(Directory.GetCurrentDirectory(), "AuditDemo");
            Directory.CreateDirectory(workDir);

            string externalWorkbookPath = Path.Combine(workDir, "ExternalSource.xlsx");
            string updatedExternalPath = Path.Combine(workDir, "ExternalSourceUpdated.xlsx");
            string sourceWorkbookPath = Path.Combine(workDir, "SourceWorkbook.xlsx");
            string auditedWorkbookPath = Path.Combine(workDir, "SourceWorkbook_Audited.xlsx");

            try
            {
                // -------------------------------------------------
                // Step 1: Create the external workbook (original)
                // -------------------------------------------------
                var externalWb = new Workbook();
                Worksheet extSheet = externalWb.Worksheets[0];
                extSheet.Name = "Data";
                extSheet.Cells["A1"].PutValue("OriginalValue");
                externalWb.Save(externalWorkbookPath);
                Console.WriteLine($"Created original external workbook at: {externalWorkbookPath}");

                // -------------------------------------------------
                // Step 2: Create a copy that will represent the updated source
                // -------------------------------------------------
                File.Copy(externalWorkbookPath, updatedExternalPath, true);
                if (File.Exists(updatedExternalPath))
                {
                    var updatedExternalWb = new Workbook(updatedExternalPath);
                    updatedExternalWb.Worksheets[0].Cells["A1"].PutValue("UpdatedValue");
                    updatedExternalWb.Save(updatedExternalPath);
                    Console.WriteLine($"Created updated external workbook at: {updatedExternalPath}");
                }
                else
                {
                    Console.Error.WriteLine("Failed to copy the external workbook.");
                    return;
                }

                // -------------------------------------------------
                // Step 3: Create the source workbook and add an external link
                // -------------------------------------------------
                var sourceWb = new Workbook();
                Worksheet srcSheet = sourceWb.Worksheets[0];
                srcSheet.Name = "Main";
                srcSheet.Cells["A1"].PutValue("Link to external");
                // Add external link referencing the original external workbook
                sourceWb.Worksheets.ExternalLinks.Add(externalWorkbookPath, new string[] { "Data!A1" });
                sourceWb.Save(sourceWorkbookPath);
                Console.WriteLine($"Created source workbook with external link at: {sourceWorkbookPath}");

                // -------------------------------------------------
                // Step 4: Open the source workbook for auditing
                // -------------------------------------------------
                if (!File.Exists(sourceWorkbookPath))
                {
                    Console.Error.WriteLine("Source workbook not found.");
                    return;
                }

                using (var auditWb = new Workbook(sourceWorkbookPath))
                {
                    ExternalLinkCollection links = auditWb.Worksheets.ExternalLinks;
                    if (links.Count == 0)
                    {
                        Console.WriteLine("No external links found in the workbook.");
                    }
                    else
                    {
                        for (int i = 0; i < links.Count; i++)
                        {
                            var link = links[i];
                            Console.WriteLine($"External Link #{i + 1}");
                            Console.WriteLine($"  Original DataSource: {link.DataSource}");

                            // Update the DataSource to the new path
                            link.DataSource = updatedExternalPath;
                            Console.WriteLine($"  Updated DataSource: {link.DataSource}");
                        }

                        // Save the audited workbook
                        auditWb.Save(auditedWorkbookPath);
                        Console.WriteLine($"Audited workbook saved at: {auditedWorkbookPath}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
