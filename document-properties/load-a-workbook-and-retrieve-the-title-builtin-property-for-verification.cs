// Title: How to load an Excel workbook and read its built‑in Title property with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells read built‑in Title property from an Excel file | Get workbook Title document property using Aspose.Cells .NET API | Retrieve the Title metadata of a .xlsx workbook with Aspose.Cells in C# | Example code to access Excel built‑in document properties (Title) via Aspose.Cells | Load an Excel workbook and check its Title property programmatically with Aspose.Cells
// Tags: read built-in Title property Aspose.Cells | load Excel workbook C# Aspose.Cells | retrieve Excel metadata Title .NET | Aspose.Cells built-in document properties access | C# example get Excel Title property

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsTitlePropertyDemo
{
    // The sample program checks for a specified Excel file, creates a workbook with a Title built‑in property if the file is missing, saves it, then loads the workbook and reads the Title property via the BuiltInDocumentProperties collection, outputting the value or indicating its absence, with comprehensive exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to use.
            string workbookPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";

            try
            {
                // If the file does not exist, create a simple workbook and set the Title property.
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"File \"{workbookPath}\" not found. Creating a sample workbook with a Title property.");

                    Workbook sampleWorkbook = new Workbook();

                    // Set the built‑in Title property.
                    DocumentProperty titleProp = sampleWorkbook.BuiltInDocumentProperties["Title"];
                    titleProp.Value = "Demo Workbook Title";

                    // Optionally add some data so the file is not empty.
                    Worksheet sheet = sampleWorkbook.Worksheets[0];
                    sheet.Cells["A1"].PutValue("Sample Data");

                    // Save the workbook.
                    sampleWorkbook.Save(workbookPath);
                    Console.WriteLine($"Sample workbook saved to \"{workbookPath}\".");
                }

                // Load the workbook from the specified path.
                Console.WriteLine($"Loading workbook from \"{workbookPath}\"...");
                Workbook workbook = new Workbook(workbookPath);

                // Retrieve the built‑in Title property.
                DocumentProperty builtInTitle = workbook.BuiltInDocumentProperties["Title"];
                if (builtInTitle == null)
                {
                    Console.WriteLine("The Title built‑in property does not exist in this workbook.");
                }
                else
                {
                    // The Value may be null if it has never been set.
                    object titleValue = builtInTitle.Value;
                    string displayValue = titleValue != null ? titleValue.ToString() : "<null>";
                    Console.WriteLine($"Title property value: {displayValue}");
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
