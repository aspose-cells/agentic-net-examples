// Title: Add the same custom ContentTypeProperty to all Excel workbooks in a folder with Aspose.Cells for .NET
// Common Searches: how can I add a custom ContentTypeProperty to every Excel file in a directory using Aspose.Cells C# | batch update IsNillable flag on a ContentTypeProperty across multiple workbooks with Aspose.Cells | C# code to apply the same metadata property to all .xlsx and .xls files in a folder | automate adding shared custom property to Excel workbooks using Aspose.Cells library | Aspose.Cells example for iterating over a folder and setting ContentTypeProperties
// Tags: batch add ContentTypeProperty Aspose.Cells | set IsNillable flag on workbook property C# | apply shared metadata to multiple Excel files | iterate over folder to modify Excel workbooks Aspose.Cells | custom content type property automation .xlsx

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AddContentTypePropertyBatch
{
    // The C# program scans a given directory for Excel and ODS files, loads each workbook with Aspose.Cells, adds or updates a shared ContentTypeProperty named "SharedProperty" (value "SharedValue", type "text") with the IsNillable flag enabled, and saves the modified files to an output subfolder.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the directory that contains the workbooks.
            // If a path is supplied as the first argument it is used,
            // otherwise the current working directory is used.
            string inputDirectory = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(inputDirectory))
            {
                Console.WriteLine($"Error: The directory \"{inputDirectory}\" does not exist.");
                return;
            }

            // Create an output folder to store the modified workbooks.
            string outputDirectory = Path.Combine(inputDirectory, "output");
            Directory.CreateDirectory(outputDirectory);

            // Supported Excel file extensions.
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods" };

            // Gather all workbook files in the input directory.
            var workbookFiles = Directory.GetFiles(inputDirectory)
                                         .Where(f => extensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
                                         .ToArray();

            if (workbookFiles.Length == 0)
            {
                Console.WriteLine("No workbook files were found in the specified directory.");
                return;
            }

            // Define the shared ContentTypeProperty that will be added to each workbook.
            const string propertyName = "SharedProperty";
            const string propertyValue = "SharedValue";
            const string propertyType = "text";

            foreach (string filePath in workbookFiles)
            {
                try
                {
                    Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // Try to retrieve an existing property with the same name.
                    ContentTypeProperty existingProperty = null;
                    try
                    {
                        existingProperty = workbook.ContentTypeProperties[propertyName];
                    }
                    catch
                    {
                        // Indexer throws if the property does not exist; ignore.
                    }

                    if (existingProperty != null)
                    {
                        // Update the existing property.
                        existingProperty.Value = propertyValue;
                        existingProperty.Type = propertyType;
                        existingProperty.IsNillable = true;
                    }
                    else
                    {
                        // Add a new property and set its IsNillable flag.
                        workbook.ContentTypeProperties.Add(propertyName, propertyValue, propertyType);
                        workbook.ContentTypeProperties[propertyName].IsNillable = true;
                    }

                    // Save the modified workbook to the output folder, preserving the original file name.
                    string outputPath = Path.Combine(outputDirectory, Path.GetFileName(filePath));
                    workbook.Save(outputPath);
                    Console.WriteLine($"Saved updated workbook to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing \"{filePath}\": {ex.Message}");
                }
            }

            Console.WriteLine("All files have been processed.");
        }
    }
}
