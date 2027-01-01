// Title: How to save an Aspose.Cells workbook as HTML to a UNC network share using a custom IFilePathProvider in C#
// Common Searches: C# Aspose.Cells save workbook as HTML to UNC path using custom IFilePathProvider | how to verify write access on a network share before exporting HTML with Aspose.Cells | implement IFilePathProvider that returns UNC paths for Aspose.Cells HTML output | Aspose.Cells HTML export to \\Server\Share folder example in C# | validate UNC directory existence and permissions with Aspose.Cells
// Tags: IFilePathProvider UNC implementation | Aspose.Cells HTML export to network share | UNC write permission validation C# | save workbook as HTML Aspose.Cells | network share path handling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells; // IFilePathProvider is defined in this namespace

namespace AsposeCellsUncExample
{
    // Custom implementation of IFilePathProvider that returns a UNC path for a given file name
    // The example shows how to create a custom NetworkShareFilePathProvider that implements IFilePathProvider to build full UNC paths, validates that the UNC directory exists and is writable, generates a sample workbook, and saves it as an HTML file to the network share using Aspose.Cells' Save method with SaveFormat.Html, including error handling for the save operation.
    public class NetworkShareFilePathProvider : IFilePathProvider
    {
        private readonly string _uncRoot;

        public NetworkShareFilePathProvider(string uncRoot)
        {
            if (string.IsNullOrWhiteSpace(uncRoot))
                throw new ArgumentException("UNC root path cannot be null or empty.", nameof(uncRoot));

            // Ensure the UNC root does not end with a directory separator
            _uncRoot = uncRoot.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }

        // Required by IFilePathProvider – returns the full path for a file name
        public string GetFullName(string fileName)
        {
            if (string.IsNullOrWhiteSpace(fileName))
                throw new ArgumentException("File name cannot be null or empty.", nameof(fileName));

            return Path.Combine(_uncRoot, fileName);
        }

        // Optional helper – same functionality as GetFullName
        public string GetFilePath(string fileName) => GetFullName(fileName);
    }

    class Program
    {
        static void Main()
        {
            // UNC network share where HTML files will be stored
            // Example: \\ServerName\SharedFolder\Exports
            string uncPath = @"\\MyServer\SharedFolder\Exports";

            // Validate that the UNC path is reachable and writable
            if (!ValidateUncPath(uncPath))
            {
                Console.WriteLine("UNC path validation failed. Ensure the network share is reachable and you have write permissions.");
                return;
            }

            // Create an instance of the custom file path provider
            IFilePathProvider filePathProvider = new NetworkShareFilePathProvider(uncPath);

            // Build a simple workbook with sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SalesReport";

            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(150);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(200);
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(75);

            // Determine the HTML file name and resolve the full UNC path using the provider
            string htmlFileName = "SalesReport.html";
            string fullHtmlPath = filePathProvider.GetFullName(htmlFileName);

            // Save the workbook as HTML to the UNC location
            try
            {
                workbook.Save(fullHtmlPath, SaveFormat.Html);
                Console.WriteLine($"Workbook successfully saved as HTML to UNC path: {fullHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook to UNC path: {ex.Message}");
            }
        }

        // Helper method to verify that a UNC directory exists and is writable
        private static bool ValidateUncPath(string uncPath)
        {
            try
            {
                if (!Directory.Exists(uncPath))
                {
                    Console.WriteLine($"UNC directory does not exist: {uncPath}");
                    return false;
                }

                // Attempt to create and delete a temporary file to confirm write access
                string testFilePath = Path.Combine(uncPath, "AsposeCells_UncTest.tmp");
                File.WriteAllText(testFilePath, "test");
                File.Delete(testFilePath);

                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"UNC validation exception: {ex.Message}");
                return false;
            }
        }
    }
}
