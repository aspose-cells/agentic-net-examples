// Title: C# – Update Excel external link path and create a placeholder workbook when the source file is missing using Aspose.Cells
// Common Searches: Aspose.Cells C# update external link path after source workbook is deleted | how to replace broken external workbook reference with a new file in .NET | C# code to detect missing external link DataSource and create placeholder Excel file | refresh linked data sources in Aspose.Cells after changing external link location | handle FileNotFoundException for external links when updating Excel workbook with Aspose.Cells
// Tags: update external link DataSource Aspose.Cells | handle missing external workbook .NET | create placeholder Excel file programmatically | refresh linked data sources Aspose.Cells | external link path correction Excel workbook

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkPathUpdater
{
    // The sample creates an external workbook and a source workbook that references it, then deletes the original external file to simulate a missing link. It loads the source workbook, iterates through its ExternalLinkCollection, detects missing DataSource files, creates a placeholder external workbook if needed, updates each link's DataSource path, reloads the external workbooks, calls UpdateLinkedDataSource and CalculateFormula, and finally saves the updated source workbook while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Define directories and file names
            string baseDir = Path.GetFullPath("DemoFiles");
            string sourceWorkbookPath = Path.Combine(baseDir, "SourceWorkbook.xlsx");
            string originalExternalPath = Path.Combine(baseDir, "ExternalData.xlsx");
            string newExternalPath = Path.Combine(baseDir, "NewExternalData.xlsx");

            // Ensure the demo directory exists
            Directory.CreateDirectory(baseDir);

            // -----------------------------------------------------------------
            // Step 1: Create an external workbook (the data source)
            // -----------------------------------------------------------------
            CreateExternalWorkbook(originalExternalPath, "Original Data");

            // Step 2: Create a source workbook that references the external workbook
            CreateSourceWorkbookWithExternalLink(sourceWorkbookPath, originalExternalPath);

            // -----------------------------------------------------------------
            // Step 3: Simulate missing external file by deleting the original file
            // -----------------------------------------------------------------
            try
            {
                File.Delete(originalExternalPath);
                Console.WriteLine($"Deleted original external file to simulate missing file: {originalExternalPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Could not delete original external file. {ex.Message}");
            }

            // -----------------------------------------------------------------
            // Step 4: Attempt to update the external link to a new file location
            // -----------------------------------------------------------------
            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(sourceWorkbookPath);

                // Iterate through all external links in the workbook
                ExternalLinkCollection externalLinks = sourceWorkbook.Worksheets.ExternalLinks;
                if (externalLinks.Count == 0)
                {
                    Console.WriteLine("No external links found in the workbook.");
                }
                else
                {
                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        ExternalLink link = externalLinks[i];
                        Console.WriteLine($"Processing external link #{i + 1}: Current DataSource = '{link.DataSource}'");

                        // Check if the current data source file exists
                        if (!File.Exists(link.DataSource))
                        {
                            Console.WriteLine($"  -> Data source file not found: {link.DataSource}");
                            // Attempt to replace with the new external file path
                            Console.WriteLine($"  -> Updating DataSource to new path: {newExternalPath}");

                            // Verify that the new external file exists; if not, create it
                            if (!File.Exists(newExternalPath))
                            {
                                Console.WriteLine($"  -> New external file does not exist. Creating placeholder file at {newExternalPath}");
                                CreateExternalWorkbook(newExternalPath, "New Data");
                            }

                            // Update the DataSource property
                            link.DataSource = newExternalPath;
                            Console.WriteLine($"  -> DataSource updated successfully.");
                        }
                        else
                        {
                            Console.WriteLine("  -> Data source file exists. No update required.");
                        }
                    }

                    // After fixing paths, attempt to refresh the linked data
                    // Load the external workbook(s) that correspond to the updated links
                    Workbook[] externalWorkbooks = new Workbook[externalLinks.Count];
                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        string ds = externalLinks[i].DataSource;
                        if (File.Exists(ds))
                        {
                            externalWorkbooks[i] = new Workbook(ds);
                        }
                        else
                        {
                            // This should not happen because we just ensured the file exists,
                            // but guard against race conditions.
                            Console.WriteLine($"Error: Expected external file not found after update: {ds}");
                            externalWorkbooks[i] = null;
                        }
                    }

                    // Remove any null entries before calling UpdateLinkedDataSource
                    externalWorkbooks = Array.FindAll(externalWorkbooks, w => w != null);

                    // Update linked data sources
                    sourceWorkbook.UpdateLinkedDataSource(externalWorkbooks);
                    sourceWorkbook.CalculateFormula();

                    // Save the updated workbook
                    string updatedWorkbookPath = Path.Combine(baseDir, "SourceWorkbook_Updated.xlsx");
                    sourceWorkbook.Save(updatedWorkbookPath);
                    Console.WriteLine($"Updated workbook saved to: {updatedWorkbookPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred while updating external links: {ex.Message}");
            }

            Console.WriteLine("Processing complete. Press any key to exit.");
            Console.ReadKey();
        }

        /// <summary>
        /// Creates a simple workbook with a single cell containing the specified text.
        /// </summary>
        /// <param name="filePath">Full path where the workbook will be saved.</param>
        /// <param name="cellContent">Text to place in cell A1.</param>
        private static void CreateExternalWorkbook(string filePath, string cellContent)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Cells["A1"].PutValue(cellContent);
                wb.Save(filePath);
                Console.WriteLine($"External workbook created: {filePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create external workbook at {filePath}. Error: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Creates a source workbook that contains a formula referencing an external workbook.
        /// </summary>
        /// <param name="sourcePath">Path where the source workbook will be saved.</param>
        /// <param name="externalPath">Path to the external workbook to be linked.</param>
        private static void CreateSourceWorkbookWithExternalLink(string sourcePath, string externalPath)
        {
            try
            {
                Workbook sourceWb = new Workbook();
                Worksheet ws = sourceWb.Worksheets[0];
                // Formula that references the external workbook's Sheet1!A1
                ws.Cells["A1"].Formula = $"='[{Path.GetFileName(externalPath)}]Sheet1'!A1";

                // Add the external link to the workbook's collection so Aspose.Cells knows about it
                sourceWb.Worksheets.ExternalLinks.Add(externalPath, new string[] { "Sheet1!A1" });

                // Save the source workbook
                sourceWb.Save(sourcePath);
                Console.WriteLine($"Source workbook with external link created: {sourcePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create source workbook at {sourcePath}. Error: {ex.Message}");
                throw;
            }
        }
    }
}
