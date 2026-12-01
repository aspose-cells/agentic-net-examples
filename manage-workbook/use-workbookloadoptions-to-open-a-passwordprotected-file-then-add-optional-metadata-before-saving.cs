// Title: Load a password‑protected XLSX using Aspose.Cells LoadOptions, edit built‑in and custom document properties, and save it unprotected (C#)
// Common Searches: C# Aspose.Cells example for opening a password‑protected Excel file using LoadOptions | How to change Author and Title properties in an Excel workbook with Aspose.Cells .NET | Remove password protection and add a custom property to an XLSX file using Aspose.Cells C# | Save an unprotected copy of a protected workbook after updating metadata with Aspose.Cells
// Tags: load encrypted Excel file with LoadOptions Aspose.Cells | edit built‑in document properties Aspose.Cells | add or update custom document property Aspose.Cells | save workbook without password Aspose.Cells | modify Excel workbook metadata C# Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPasswordProtectedDemo
{
    // The sample demonstrates using Aspose.Cells LoadOptions with a password to open a protected XLSX file, updating the Author and Title built‑in properties, adding or updating a custom property (e.g., ReviewedBy), and then saving the workbook as an unprotected file.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the password‑protected input workbook (e.g., "protected.xlsx")
        /// args[1] - Password for the input workbook (e.g., "Secret123")
        /// args[2] - Path for the output workbook (e.g., "unprotected_with_metadata.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsPasswordProtectedDemo <inputFile> <password> <outputFile>");
                Console.WriteLine("Example: AsposeCellsPasswordProtectedDemo protected.xlsx Secret123 output.xlsx");
                return;
            }

            string inputPath = args[0];
            string password = args[1];
            string outputPath = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Configure LoadOptions with the password for the protected workbook.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                loadOptions.Password = password;

                // Load the workbook using the constructor that accepts a file name and LoadOptions.
                using (Workbook workbook = new Workbook(inputPath, loadOptions))
                {
                    Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                    // -----------------------------------------------------------------
                    // OPTIONAL METADATA: Add or modify built‑in and custom properties.
                    // -----------------------------------------------------------------

                    // Built‑in property example: Author
                    if (workbook.BuiltInDocumentProperties["Author"] != null)
                    {
                        workbook.BuiltInDocumentProperties["Author"].Value = "John Doe";
                        Console.WriteLine("Built‑in property 'Author' set to 'John Doe'.");
                    }

                    // Built‑in property example: Title
                    if (workbook.BuiltInDocumentProperties["Title"] != null)
                    {
                        workbook.BuiltInDocumentProperties["Title"].Value = "Processed Workbook";
                        Console.WriteLine("Built‑in property 'Title' set to 'Processed Workbook'.");
                    }

                    // Custom property example: ReviewedBy
                    const string customPropName = "ReviewedBy";
                    if (workbook.CustomDocumentProperties[customPropName] != null)
                    {
                        workbook.CustomDocumentProperties[customPropName].Value = "Jane Smith";
                        Console.WriteLine($"Custom property '{customPropName}' updated to 'Jane Smith'.");
                    }
                    else
                    {
                        workbook.CustomDocumentProperties.Add(customPropName, "Jane Smith");
                        Console.WriteLine($"Custom property '{customPropName}' added with value 'Jane Smith'.");
                    }

                    // Save the workbook to the specified output path.
                    // The workbook will be saved without a password (unprotected) unless you set a new password.
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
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
