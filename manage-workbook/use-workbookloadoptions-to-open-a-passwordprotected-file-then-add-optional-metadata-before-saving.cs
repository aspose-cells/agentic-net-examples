// Title: Load a password‑protected XLSX workbook with Aspose.Cells LoadOptions, modify built‑in and custom document properties, and save the file in C#
// Common Searches: C# Aspose.Cells load encrypted Excel file using LoadOptions with password | How to set built‑in document properties like Author and Title in an Aspose.Cells workbook | Add custom document properties to an Excel workbook before saving with Aspose.Cells .NET | Save a password‑protected workbook after updating metadata using Aspose.Cells | Aspose.Cells example for opening, editing metadata, and saving a protected XLSX file
// Tags: load password protected XLSX with Aspose.Cells LoadOptions | modify built‑in document properties Aspose.Cells | add custom document properties to workbook .NET | save workbook after metadata changes Aspose.Cells | Aspose.Cells encrypted Excel handling C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPasswordProtectedDemo
{
    // The C# program uses Aspose.Cells LoadOptions with a password to open a protected XLSX file, updates built‑in properties (Author, Title) and adds custom properties (ProcessedBy, ProcessedOn), then saves the workbook to a new location, handling command‑line arguments and output directory creation.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsPasswordProtectedDemo <inputFilePath> <password> <outputFilePath>");
                return;
            }

            string inputFilePath = args[0];
            string password = args[1];
            string outputFilePath = args[2];

            if (!File.Exists(inputFilePath))
            {
                Console.WriteLine($"Error: Input file does not exist: {inputFilePath}");
                return;
            }

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputFilePath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Configure load options with the password
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };

                // Load the workbook using the password‑protected options
                using (Workbook workbook = new Workbook(inputFilePath, loadOptions))
                {
                    Console.WriteLine($"Workbook loaded successfully. Worksheets count: {workbook.Worksheets.Count}");

                    // Set built‑in document properties
                    workbook.BuiltInDocumentProperties["Author"].Value = "John Doe";
                    workbook.BuiltInDocumentProperties["Title"].Value = "Processed Workbook";

                    // Add custom document properties
                    workbook.CustomDocumentProperties.Add("ProcessedBy", "AsposeCellsPasswordProtectedDemo");
                    workbook.CustomDocumentProperties.Add("ProcessedOn", DateTime.Now);

                    // Save the modified workbook
                    workbook.Save(outputFilePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to: {outputFilePath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
