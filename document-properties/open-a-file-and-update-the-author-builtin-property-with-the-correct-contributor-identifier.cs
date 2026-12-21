// Title: How to update the Author built‑in document property of an existing Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to change the Author built‑in property of an XLSX file with Aspose.Cells | Aspose.Cells set workbook built‑in Author property from command‑line arguments | Programmatically modify Excel document Author metadata using Aspose.Cells .NET | Update built‑in document properties in an existing spreadsheet with Aspose.Cells | Overwrite original Excel file after updating Author property via Aspose.Cells
// Tags: Aspose.Cells set built‑in Author property | update Excel workbook metadata C# | modify built‑in document properties Aspose.Cells | save workbook overwriting original file Aspose.Cells | command‑line argument handling Aspose.Cells example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace UpdateAuthorProperty
{
    // The sample validates two command‑line arguments (input file path and author identifier), loads the specified Excel workbook with Aspose.Cells, assigns the new value to the built‑in Author property via Workbook.BuiltInDocumentProperties.Author (or the indexer), saves the workbook back to the same location in XLSX format, and outputs success or detailed error information.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: UpdateAuthorProperty <inputFilePath> <authorIdentifier>");
                return;
            }

            string inputFilePath = args[0];
            string authorIdentifier = args[1];

            // Verify the input file exists
            if (!File.Exists(inputFilePath))
            {
                Console.WriteLine($"Error: The file \"{inputFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputFilePath);

                // Update the Author built‑in property
                // Two equivalent ways are shown; the direct property is preferred for clarity
                workbook.BuiltInDocumentProperties.Author = authorIdentifier;

                // Alternatively, using the indexer:
                // workbook.BuiltInDocumentProperties["Author"].Value = authorIdentifier;

                // Save the workbook, overwriting the original file
                workbook.Save(inputFilePath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully updated Author property to \"{authorIdentifier}\" in \"{inputFilePath}\".");
            }
            catch (Exception ex)
            {
                // Output detailed error information without suppressing it
                Console.WriteLine("An error occurred while updating the Author property:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
