// Title: Add comprehensive error handling for updating external link paths from a Ribbon command using Aspose.Cells in C#
// Common Searches: c# Aspose.Cells update external link paths with try‑catch in ribbon add‑in | how to validate external folder before updating workbook external links Aspose.Cells | capture per‑link errors when changing external link DataSource in Aspose.Cells | use AggregateException to report multiple external link update failures in C# | save workbook after external link path changes with error logging Aspose.Cells
// Tags: external link path update error handling Aspose.Cells | aggregateexception for multiple external link failures | ribbon command workbook external links validation | per‑link exception collection Aspose.Cells | folder existence check before external link update

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkPathUpdater
{
    // The sample loads a workbook, verifies the target folder, iterates through each external link to rebuild its DataSource path, records individual link errors, throws an AggregateException if any updates fail, logs detailed messages, and saves the workbook, with top‑level try/catch for fatal errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Example arguments (in a real Ribbon scenario these would come from UI controls)
            string workbookPath = @"C:\Demo\SourceWorkbook.xlsx";
            string newExternalFolder = @"C:\Demo\ExternalLinks";

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    Console.WriteLine($"Loaded workbook: {workbookPath}");

                    // Perform the update (this mimics the Ribbon command handler)
                    OnUpdateExternalLinksClicked(workbook, newExternalFolder);

                    // Save the workbook after successful update
                    string updatedPath = Path.Combine(
                        Path.GetDirectoryName(workbookPath) ?? string.Empty,
                        $"Updated_{Path.GetFileName(workbookPath)}");

                    workbook.Save(updatedPath);
                    Console.WriteLine($"Workbook saved with updated external links: {updatedPath}");
                }
            }
            catch (Exception ex)
            {
                // Top‑level unexpected errors (e.g., file not found, permission issues)
                Console.Error.WriteLine($"Fatal error: {ex.GetType().Name} - {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Simulates the Ribbon button click handler.
        /// Wraps the core update logic with comprehensive error handling.
        /// </summary>
        /// <param name="workbook">The workbook whose external links should be updated.</param>
        /// <param name="newFolder">The folder that contains the new external files.</param>
        private static void OnUpdateExternalLinksClicked(Workbook workbook, string newFolder)
        {
            Console.WriteLine("Starting external link path update...");

            // Validate the target folder before touching the workbook
            if (!Directory.Exists(newFolder))
            {
                Console.Error.WriteLine($"Error: Target folder does not exist – \"{newFolder}\"");
                return;
            }

            try
            {
                // Core operation – update each external link's data source
                UpdateExternalLinkPaths(workbook, newFolder);
                Console.WriteLine("External link path update completed successfully.");
            }
            catch (AggregateException aggEx)
            {
                // Multiple link‑specific errors were collected
                Console.Error.WriteLine("One or more external link updates failed:");
                foreach (var inner in aggEx.InnerExceptions)
                {
                    Console.Error.WriteLine($"  - {inner.GetType().Name}: {inner.Message}");
                }
            }
            catch (Exception ex)
            {
                // Unexpected error during the update process
                Console.Error.WriteLine($"Unexpected error while updating external links: {ex.GetType().Name} - {ex.Message}");
                throw; // re‑throw to let the top‑level handler log and exit
            }
        }

        /// <summary>
        /// Updates the DataSource property of every external link in the workbook.
        /// Errors for individual links are captured and reported without aborting the whole operation.
        /// </summary>
        /// <param name="workbook">Workbook containing external links.</param>
        /// <param name="newFolder">Folder that holds the new external files.</param>
        private static void UpdateExternalLinkPaths(Workbook workbook, string newFolder)
        {
            // Collect per‑link exceptions so we can throw an AggregateException at the end
            List<Exception> linkErrors = new List<Exception>();

            // External links are stored in the WorksheetCollection.ExternalLinks collection
            ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;

            if (externalLinks == null || externalLinks.Count == 0)
            {
                Console.WriteLine("No external links found in the workbook.");
                return;
            }

            for (int i = 0; i < externalLinks.Count; i++)
            {
                ExternalLink link = externalLinks[i];
                try
                {
                    // Original data source (could be a relative or absolute path)
                    string originalSource = link.DataSource;
                    if (string.IsNullOrWhiteSpace(originalSource))
                    {
                        throw new InvalidDataException("External link DataSource is empty or null.");
                    }

                    // Determine the file name part of the original source
                    string fileName = Path.GetFileName(originalSource);
                    if (string.IsNullOrEmpty(fileName))
                    {
                        throw new InvalidDataException($"Unable to extract file name from DataSource \"{originalSource}\".");
                    }

                    // Build the new absolute path
                    string newPath = Path.Combine(newFolder, fileName);

                    // Verify that the target file actually exists before assigning
                    if (!File.Exists(newPath))
                    {
                        throw new FileNotFoundException($"Target external file not found: \"{newPath}\".");
                    }

                    // Update the link's data source
                    link.DataSource = newPath;
                    Console.WriteLine($"Link {i}: Updated DataSource to \"{newPath}\".");
                }
                catch (Exception linkEx)
                {
                    // Capture the exception but continue processing other links
                    linkErrors.Add(new Exception($"Link index {i} (original source \"{link.DataSource}\") – {linkEx.Message}", linkEx));
                }
            }

            // If any link failed, surface them as an AggregateException
            if (linkErrors.Count > 0)
            {
                throw new AggregateException("One or more external link updates failed.", linkErrors);
            }
        }
    }
}
