// Title: Update external link DataSource paths and recalculate formulas after moving source workbooks with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change external link DataSource path after moving source workbook | Refresh linked Excel formulas when source file location changes using Aspose.Cells | C# code to update external links and recalculate formulas in an Excel workbook | How to load external workbooks and call UpdateLinkedDataSource in Aspose.Cells | Move source Excel files and fix external references programmatically with Aspose.Cells
// Tags: external link path adjustment Aspose.Cells | formula recalculation after external source move | linked data source loading Aspose.Cells C# | UpdateLinkedDataSource usage example | change external link collection directory | save workbook with updated external references

using System;
using System.IO;
using Aspose.Cells;

namespace UpdateExternalLinkPaths
{
    // The sample loads a main workbook, iterates its ExternalLinkCollection, rebuilds each link's DataSource to point to a new source directory, optionally loads the external workbooks, updates linked data sources via UpdateLinkedDataSource, recalculates all formulas, and saves the modified workbook to a separate file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration – adjust these paths to match your environment.
            // -----------------------------------------------------------------
            // Path to the workbook that contains external links (the "consumer" workbook).
            string mainWorkbookPath = Path.GetFullPath("Data/MainWorkbook.xlsx");

            // Original directory where the source workbooks were located.
            // (Not used directly, but kept for reference.)
            string originalSourceDir = Path.GetFullPath("Data/OriginalSources");

            // New directory where the source workbooks have been moved.
            string newSourceDir = Path.GetFullPath("Data/NewSources");

            // Ensure the new source directory exists.
            if (!Directory.Exists(newSourceDir))
            {
                Console.WriteLine($"Error: New source directory does not exist: {newSourceDir}");
                return;
            }

            // -----------------------------------------------------------------
            // Load the main workbook.
            // -----------------------------------------------------------------
            if (!File.Exists(mainWorkbookPath))
            {
                Console.WriteLine($"Error: Main workbook not found at {mainWorkbookPath}");
                return;
            }

            Workbook mainWorkbook = null;
            try
            {
                mainWorkbook = new Workbook(mainWorkbookPath);
                Console.WriteLine($"Loaded main workbook: {mainWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load main workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Update each external link's DataSource to point to the new directory.
            // -----------------------------------------------------------------
            ExternalLinkCollection externalLinks = mainWorkbook.Worksheets.ExternalLinks;
            if (externalLinks == null || externalLinks.Count == 0)
            {
                Console.WriteLine("No external links found in the workbook.");
            }
            else
            {
                Console.WriteLine($"Found {externalLinks.Count} external link(s). Updating paths...");

                foreach (ExternalLink link in externalLinks)
                {
                    // The DataSource property may contain a full path or just a file name.
                    // We extract the file name and rebuild the full path using the new directory.
                    string originalDataSource = link.DataSource;
                    string fileName = Path.GetFileName(originalDataSource);

                    if (string.IsNullOrEmpty(fileName))
                    {
                        Console.WriteLine($"Skipping link with empty DataSource.");
                        continue;
                    }

                    string updatedPath = Path.Combine(newSourceDir, fileName);
                    link.DataSource = updatedPath;

                    Console.WriteLine($"Updated link: '{originalDataSource}' => '{updatedPath}'");
                }
            }

            // -----------------------------------------------------------------
            // Load the external workbooks from the new location so that formulas can be refreshed.
            // This step is optional if you only need the paths updated, but it ensures that
            // the values from external sources are pulled into the main workbook.
            // -----------------------------------------------------------------
            Workbook[] externalWorkbooks = new Workbook[externalLinks.Count];
            for (int i = 0; i < externalLinks.Count; i++)
            {
                string sourcePath = externalLinks[i].DataSource;
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Warning: External workbook not found at {sourcePath}");
                    externalWorkbooks[i] = null;
                    continue;
                }

                try
                {
                    externalWorkbooks[i] = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded external workbook: {sourcePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load external workbook '{sourcePath}': {ex.Message}");
                    externalWorkbooks[i] = null;
                }
            }

            // -----------------------------------------------------------------
            // Refresh linked data sources and recalculate formulas.
            // -----------------------------------------------------------------
            try
            {
                // Remove any null entries before calling UpdateLinkedDataSource.
                Workbook[] validExternalWorkbooks = Array.FindAll(externalWorkbooks, wb => wb != null);
                if (validExternalWorkbooks.Length > 0)
                {
                    mainWorkbook.UpdateLinkedDataSource(validExternalWorkbooks);
                    Console.WriteLine("External data sources updated successfully.");
                }
                else
                {
                    Console.WriteLine("No valid external workbooks were loaded; skipping UpdateLinkedDataSource.");
                }

                // Recalculate all formulas so that the workbook reflects the new data.
                mainWorkbook.CalculateFormula();
                Console.WriteLine("Formulas recalculated.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during data source update or calculation: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // Save the updated workbook to a new file (preserve original).
            // -----------------------------------------------------------------
            string outputDir = Path.GetFullPath("Output");
            if (!Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            string outputPath = Path.Combine(outputDir, "MainWorkbook_Updated.xlsx");
            try
            {
                mainWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Updated workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save updated workbook: {ex.Message}");
            }

            // Clean up
            mainWorkbook.Dispose();
            foreach (var wb in externalWorkbooks)
                wb?.Dispose();

            Console.WriteLine("Process completed.");
        }
    }
}
