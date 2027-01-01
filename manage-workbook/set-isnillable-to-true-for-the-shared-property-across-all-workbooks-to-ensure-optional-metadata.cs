using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace SetIsNillableForSharedProperty
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage: SetIsNillableForSharedProperty.exe <folderPath> [propertyName]
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Please provide the folder path containing workbooks.");
                Console.WriteLine("Optional second argument: name of the shared content type property (default: \"SharedProperty\").");
                return;
            }

            string folderPath = args[0];
            string propertyName = args.Length > 1 ? args[1] : "SharedProperty";

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Folder does not exist: {folderPath}");
                return;
            }

            string[] workbookFiles = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in folder: {folderPath}");
                return;
            }

            Console.WriteLine($"Processing {workbookFiles.Length} workbook(s) in \"{folderPath}\"...");

            foreach (string filePath in workbookFiles)
            {
                // Ensure the file actually exists before attempting to load it
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found: {filePath}");
                    continue;
                }

                try
                {
                    // Load the workbook
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        // Try to locate an existing property with the specified name
                        ContentTypeProperty property = workbook.ContentTypeProperties
                            .FirstOrDefault(p => p.Name.Equals(propertyName, StringComparison.OrdinalIgnoreCase));

                        // If it does not exist, add a new one
                        if (property == null)
                        {
                            int index = workbook.ContentTypeProperties.Add(propertyName, string.Empty, "text");
                            property = workbook.ContentTypeProperties[index];
                        }

                        // Set IsNillable to true
                        property.IsNillable = true;

                        // Save the workbook (overwrite original)
                        workbook.Save(filePath);
                        Console.WriteLine($"Updated IsNillable for \"{propertyName}\" in \"{Path.GetFileName(filePath)}\".");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Operation completed.");
        }
    }
}