// Title: Batch update the DocumentVersion built-in property to 3.0 for all Excel workbooks in a folder using Aspose.Cells for .NET
// Common Searches: C# code to set DocumentVersion property for every Excel workbook in a folder using Aspose.Cells | How to programmatically update built-in document properties of multiple .xlsx files with Aspose.Cells | Batch modify Excel file metadata (DocumentVersion) in .NET with Aspose.Cells | Iterate through a directory of Excel files and change DocumentVersion to 3.0 using Aspose.Cells | Automate bulk update of DocumentVersion built-in property for .xls, .xlsx, .xlsm files in C#
// Tags: bulk update DocumentVersion Aspose.Cells | set built-in document property Excel Aspose.Cells | iterate Excel files directory C# Aspose.Cells | overwrite workbook after metadata change Aspose.Cells | process multiple workbook document properties .NET

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace UpdateDocumentVersion
{
    // The C# console program accepts a directory path, validates it, collects all supported Excel files (.xls, .xlsx, .xlsm, .xlsb, .ods), loads each workbook with Aspose.Cells, sets the BuiltInDocumentProperties.DocumentVersion to "3.0", saves the workbook back to the original file, and logs success or errors for each file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the directory to process
            string directoryPath;
            if (args.Length > 0)
            {
                directoryPath = args[0];
                Console.WriteLine($"Using directory from command line argument: {directoryPath}");
            }
            else
            {
                Console.Write("Enter the full path of the directory containing Excel files: ");
                directoryPath = Console.ReadLine()?.Trim() ?? string.Empty;
            }

            // Validate the directory
            if (string.IsNullOrWhiteSpace(directoryPath) || !Directory.Exists(directoryPath))
            {
                Console.WriteLine("Error: The specified directory does not exist.");
                return;
            }

            // Define supported Excel extensions
            string[] supportedExtensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods" };

            // Retrieve all matching files
            var excelFiles = Directory.GetFiles(directoryPath, "*.*", SearchOption.TopDirectoryOnly)
                                      .Where(f => supportedExtensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
                                      .ToList();

            if (!excelFiles.Any())
            {
                Console.WriteLine("No Excel files found in the specified directory.");
                return;
            }

            Console.WriteLine($"Found {excelFiles.Count} Excel file(s). Beginning update...");

            foreach (var filePath in excelFiles)
            {
                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Update the DocumentVersion built‑in property
                    workbook.BuiltInDocumentProperties.DocumentVersion = "3.0";

                    // Save changes back to the same file (overwrites original)
                    workbook.Save(filePath);

                    Console.WriteLine($"Successfully updated DocumentVersion for: {Path.GetFileName(filePath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process {Path.GetFileName(filePath)}. Error: {ex.Message}");
                }
            }

            Console.WriteLine("Processing complete.");
        }
    }
}
