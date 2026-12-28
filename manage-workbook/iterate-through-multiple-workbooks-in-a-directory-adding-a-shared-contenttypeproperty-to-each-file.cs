using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AddSharedContentTypeProperty
{
    class Program
    {
        /// <summary>
        /// Adds (or updates) a shared ContentTypeProperty to every workbook found in a directory.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – path to the directory containing workbooks.
        /// If omitted, the program uses a folder named "Workbooks" located next to the executable.
        /// </param>
        static void Main(string[] args)
        {
            // ----- Configuration -------------------------------------------------
            // Directory that holds the workbooks
            string directoryPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Workbooks");

            // The shared property to add / update
            const string propertyName = "SharedProperty";
            const string propertyValue = "SharedValue";
            const string propertyType = "text"; // Allowed types: text, number, date, boolean, etc.

            // ---------------------------------------------------------------------

            if (!Directory.Exists(directoryPath))
            {
                Console.WriteLine($"Error: Directory does not exist – \"{directoryPath}\"");
                return;
            }

            // Supported workbook extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods" };

            string[] files = Directory.GetFiles(directoryPath);
            if (files.Length == 0)
            {
                Console.WriteLine($"No files found in \"{directoryPath}\".");
                return;
            }

            foreach (string filePath in files)
            {
                try
                {
                    string ext = Path.GetExtension(filePath).ToLowerInvariant();
                    if (Array.IndexOf(extensions, ext) < 0)
                    {
                        Console.WriteLine($"Skipping non‑workbook file: {Path.GetFileName(filePath)}");
                        continue;
                    }

                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Determine whether the property already exists
                    bool propertyExists = false;
                    foreach (ContentTypeProperty existingProp in workbook.ContentTypeProperties)
                    {
                        if (string.Equals(existingProp.Name, propertyName, StringComparison.OrdinalIgnoreCase))
                        {
                            // Update existing property
                            existingProp.Value = propertyValue;
                            existingProp.Type = propertyType;
                            existingProp.IsNillable = true;
                            propertyExists = true;
                            break;
                        }
                    }

                    // Add the property if it was not found
                    if (!propertyExists)
                    {
                        int index = workbook.ContentTypeProperties.Add(propertyName, propertyValue, propertyType);
                        // The Add method returns the index of the newly added property
                        ContentTypeProperty addedProp = workbook.ContentTypeProperties[index];
                        addedProp.IsNillable = true;
                    }

                    // Overwrite the original file
                    workbook.Save(filePath);
                    Console.WriteLine($"Successfully saved: {Path.GetFileName(filePath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Operation completed.");
        }
    }
}