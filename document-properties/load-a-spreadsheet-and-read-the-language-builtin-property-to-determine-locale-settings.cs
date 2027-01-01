// Title: Read the Language built‑in document property from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# example to get the Language built‑in document property from an .xlsx file | How to retrieve locale (Language) property of an Excel workbook with Aspose.Cells .NET API | C# code to read the Language built‑in property of a spreadsheet using Aspose.Cells | Determine Excel file locale by accessing Language built‑in property in Aspose.Cells
// Tags: read built‑in document properties Aspose.Cells | retrieve workbook language property Aspose.Cells | access Excel locale setting via Aspose.Cells | Aspose.Cells get Language built‑in property | C# load workbook and read built‑in properties

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLanguagePropertyDemo
{
    // The sample loads an Excel file (defaulting to sample.xlsx or a path supplied via command line), verifies its existence, creates a Workbook object, accesses the BuiltInDocumentProperties collection, checks for the "Language" property, and prints its value if present, handling missing values and any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the spreadsheet file to load.
            // Use the first command‑line argument if provided; otherwise default to "sample.xlsx".
            string filePath = args.Length > 0 ? args[0] : "sample.xlsx";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(filePath))
            {
                Console.Error.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(filePath);

                // Access the built‑in document properties collection.
                var builtInProps = workbook.BuiltInDocumentProperties;

                // Try to retrieve the "Language" built‑in property.
                if (builtInProps.Contains("Language"))
                {
                    var languageProp = builtInProps["Language"];
                    if (languageProp?.Value != null)
                    {
                        // The value is typically a string such as "en-US".
                        Console.WriteLine($"Language built‑in property value: {languageProp.Value}");
                    }
                    else
                    {
                        Console.WriteLine("The Language property exists but has no value.");
                    }
                }
                else
                {
                    Console.WriteLine("The workbook does not contain a Language built‑in property.");
                }
            }
            catch (Exception ex)
            {
                // Report any exception (e.g., corrupted file, unsupported format).
                Console.Error.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
