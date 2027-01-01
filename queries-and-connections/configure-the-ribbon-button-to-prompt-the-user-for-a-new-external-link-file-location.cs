// Title: C# console program that prompts for a new external file path and updates an Excel workbook’s external link with Aspose.Cells
// Common Searches: replace external link source in an Excel file using Aspose.Cells C# console | prompt user for file location and modify workbook external links with Aspose.Cells | update first external link datasource and save workbook in C# Aspose.Cells | set workbook AbsolutePath after changing external link path in Aspose.Cells | validate external file existence before updating Excel external links in C#
// Tags: update external link datasource Aspose.Cells | modify workbook external links C# | set workbook absolutepath Aspose.Cells | console file path prompt Aspose.Cells | save workbook with changed external link Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkUpdater
{
    // The example creates a sample workbook if needed, loads it with Aspose.Cells, checks for existing external links, asks the user to enter a new external file path via the console, validates the path, updates the first external link's DataSource, adjusts the workbook's AbsolutePath to the new directory, and saves the modified workbook to a new file while handling errors.
    static class Program
    {
        private const string SampleWorkbookPath = "sample_with_external.xlsx";

        [STAThread]
        static void Main()
        {
            try
            {
                // Ensure the demo workbook exists
                EnsureSampleWorkbook();

                // Load the workbook that will be edited
                using var workbook = new Workbook(SampleWorkbookPath);

                if (workbook.Worksheets.ExternalLinks.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any external links.");
                    return;
                }

                // Prompt the user for a new external file location
                Console.WriteLine("Enter the full path to the new external file:");
                string newExternalPath = Console.ReadLine();

                if (string.IsNullOrWhiteSpace(newExternalPath) || !File.Exists(newExternalPath))
                {
                    Console.WriteLine("Invalid file path. Operation aborted.");
                    return;
                }

                // Update the first external link's data source
                var externalLink = workbook.Worksheets.ExternalLinks[0];
                externalLink.DataSource = newExternalPath;

                // Update AbsolutePath to help with relative references
                workbook.AbsolutePath = Path.GetDirectoryName(newExternalPath);

                // Save the modified workbook to a new file
                string outputDirectory = Path.GetDirectoryName(SampleWorkbookPath) ?? Environment.CurrentDirectory;
                string outputFileName = $"updated_{Path.GetFileName(SampleWorkbookPath)}";
                string outputPath = Path.Combine(outputDirectory, outputFileName);

                workbook.Save(outputPath);
                Console.WriteLine($"External link updated successfully.\nSaved workbook to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static void EnsureSampleWorkbook()
        {
            if (!File.Exists(SampleWorkbookPath))
            {
                // Create a workbook with a dummy external link for demonstration purposes
                var demoWorkbook = new Workbook();
                demoWorkbook.Worksheets.Add("Data");
                demoWorkbook.Worksheets.ExternalLinks.Add("dummy_external.xlsx", new[] { "Data!A1" });
                demoWorkbook.Save(SampleWorkbookPath);
                demoWorkbook.Dispose();
            }
        }
    }
}
