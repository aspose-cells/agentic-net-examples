// Title: Load an Excel workbook from a UNC network share, disable compatibility checks, and save it as .xlsx to a local folder using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load workbook from UNC path and save to local directory | how to turn off Settings.CheckCompatibility before saving as xlsx with Aspose.Cells | C# create output folder if missing when saving Excel using Aspose.Cells | validate network file existence before loading workbook in Aspose.Cells | save Excel file from network share to local path using Aspose.Cells .NET
// Tags: load workbook from UNC share Aspose.Cells | disable Settings.CheckCompatibility Aspose.Cells | save workbook as SaveFormat.Xlsx Aspose.Cells | ensure output directory exists C# Excel | validate network file existence before loading Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookCompatibilityDemo
{
    // Demonstrates loading an Excel workbook from a UNC network share, turning off compatibility enforcement, ensuring the target directory exists, and saving the workbook locally as an .xlsx file with Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the UNC path to the source workbook on the network share.
            // Example: \\fileserver\shared\reports\SourceReport.xlsx
            string networkPath = @"\\fileserver\shared\reports\SourceReport.xlsx";

            // Define the local path where the modified workbook will be saved.
            // Example: C:\Distribution\ModifiedReport.xlsx
            string localOutputPath = @"C:\Distribution\ModifiedReport.xlsx";

            try
            {
                // Validate that the network file exists before attempting to load.
                if (!File.Exists(networkPath))
                {
                    Console.Error.WriteLine($"Error: The source workbook was not found at '{networkPath}'.");
                    return;
                }

                // Load the workbook from the network share.
                // Using the constructor that accepts a file name.
                Workbook workbook = new Workbook(networkPath);
                Console.WriteLine($"Workbook loaded successfully from '{networkPath}'.");
                Console.WriteLine($"Original format: {workbook.FileFormat} (SaveFormat.{workbook.FileFormat})");
                Console.WriteLine($"Worksheets count: {workbook.Worksheets.Count}");

                // ------------------------------------------------------------
                // Modify compatibility settings.
                // ------------------------------------------------------------
                // The CheckCompatibility flag determines whether Aspose.Cells
                // will enforce compatibility with earlier Excel versions (e.g., Excel 97-2003)
                // when saving. This is relevant when the target distribution format is .xls.
                // For modern .xlsx distribution we typically set it to false to avoid
                // unnecessary restrictions.
                workbook.Settings.CheckCompatibility = false;
                Console.WriteLine($"Workbook Settings.CheckCompatibility set to {workbook.Settings.CheckCompatibility}.");

                // Optionally, you can also control WPS compatibility if the target audience
                // uses WPS Office. Here we leave it at its default (false).
                // workbook.Settings.WpsCompatibility = true; // Uncomment if needed.

                // ------------------------------------------------------------
                // Ensure the output directory exists.
                // ------------------------------------------------------------
                string outputDirectory = Path.GetDirectoryName(localOutputPath);
                if (!Directory.Exists(outputDirectory))
                {
                    Directory.CreateDirectory(outputDirectory);
                    Console.WriteLine($"Created output directory: {outputDirectory}");
                }

                // Save the workbook locally.
                // Using SaveFormat.Xlsx to produce a modern Excel file.
                workbook.Save(localOutputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{localOutputPath}'.");
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and report them.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
