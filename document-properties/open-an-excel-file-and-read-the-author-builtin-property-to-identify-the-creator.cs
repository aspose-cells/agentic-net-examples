// Title: Read the Author built‑in document property from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to read the Author property from an Excel file with Aspose.Cells in C# | Aspose.Cells C# example to fetch workbook creator metadata | C# code to check if an .xlsx file contains an Author built‑in property using Aspose.Cells | create a sample Excel workbook with Author metadata using Aspose.Cells C#
// Tags: Aspose.Cells read Excel Author property C# | Aspose.Cells built‑in document properties C# | C# retrieve workbook creator metadata | Aspose.Cells create sample workbook with Author | Aspose.Cells verify Author property existence

using System;
using System.IO;
using Aspose.Cells;

namespace ReadExcelAuthorProperty
{
    // The sample program determines the Excel file path from command‑line arguments or a default location, creates a sample workbook with an Author built‑in property if the file is missing, loads the workbook with Aspose.Cells, accesses the BuiltInDocumentProperties collection, checks for the "Author" entry, and prints its value (or a placeholder when not set).
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the Excel file path.
            string filePath;
            if (args.Length > 0)
            {
                filePath = args[0];
            }
            else
            {
                Console.WriteLine("Usage: ReadExcelAuthorProperty <excel-file-path>");
                Console.WriteLine("No file path supplied. Attempting to use a default sample file \"sample.xlsx\" in the current directory.");
                filePath = Path.Combine(Directory.GetCurrentDirectory(), "sample.xlsx");
            }

            // Verify that the file exists.
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                // Optionally create a sample workbook with an Author property for demonstration.
                Console.WriteLine("Creating a sample workbook with an Author property for demonstration purposes.");
                CreateSampleWorkbook(filePath);
                Console.WriteLine($"Sample workbook created at \"{filePath}\".");
            }

            try
            {
                // Load the workbook.
                using (Workbook workbook = new Workbook(filePath))
                {
                    // Access the built‑in document properties collection.
                    var builtInProps = workbook.BuiltInDocumentProperties;

                    // The "Author" property is a built‑in property.
                    if (builtInProps.Contains("Author"))
                    {
                        var authorProp = builtInProps["Author"];
                        // The Value may be null if not set.
                        string author = authorProp?.Value?.ToString() ?? "(no author set)";
                        Console.WriteLine($"Author of \"{Path.GetFileName(filePath)}\": {author}");
                    }
                    else
                    {
                        Console.WriteLine("The workbook does not contain an \"Author\" built‑in property.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            // Create a new workbook.
            using (Workbook wb = new Workbook())
            {
                // Set some data.
                Worksheet ws = wb.Worksheets[0];
                ws.Cells["A1"].PutValue("Sample Data");
                ws.Cells["A2"].PutValue(DateTime.Now);

                // Set the Author built‑in property.
                wb.BuiltInDocumentProperties["Author"].Value = "Demo Author";

                // Save the workbook.
                wb.Save(path, SaveFormat.Xlsx);
            }
        }
    }
}
