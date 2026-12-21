// Title: Read the LinksUpToDate built‑in property and list all hyperlinks in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: asp.net read LinksUpToDate property from an Excel workbook using Aspose.Cells | how to retrieve all hyperlink addresses from an Excel file with Aspose.Cells C# | check if workbook links are up to date via Aspose.Cells built‑in document properties | create a sample .xlsx containing a hyperlink and set LinksUpToDate flag with Aspose.Cells
// Tags: read LinksUpToDate built‑in property Aspose.Cells | enumerate worksheet hyperlinks Aspose.Cells C# | create sample workbook with hyperlink Aspose.Cells | inspect built‑in document properties Excel Aspose.Cells | list hyperlink addresses Excel file Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsLinksUpToDateDemo
{
    // The example loads an existing Excel file (or creates a sample workbook with a hyperlink) using Aspose.Cells, reads the LinksUpToDate built‑in property, prints its Boolean value, and iterates through each worksheet to output every hyperlink’s sheet name and address.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                string workbookPath;

                // Determine workbook path: use argument if valid, otherwise create a sample file.
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    workbookPath = args[0];
                    Console.WriteLine($"Loading workbook from: {workbookPath}");
                }
                else
                {
                    workbookPath = "SampleLinksUpToDate.xlsx";

                    // Ensure the sample workbook is created before loading.
                    if (!File.Exists(workbookPath))
                    {
                        CreateSampleWorkbook(workbookPath);
                        Console.WriteLine($"Created sample workbook at: {workbookPath}");
                    }
                    else
                    {
                        Console.WriteLine($"Sample workbook already exists at: {workbookPath}");
                    }
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access built‑in document properties.
                BuiltInDocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;

                // Inspect the LinksUpToDate property.
                bool linksUpToDate = builtInProps.LinksUpToDate;
                Console.WriteLine($"LinksUpToDate property value: {linksUpToDate}");

                // List all hyperlinks and their target addresses.
                Console.WriteLine("\nHyperlinks found in the workbook:");
                bool anyHyperlinks = false;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Hyperlink link in sheet.Hyperlinks)
                    {
                        anyHyperlinks = true;
                        // Output the sheet name and hyperlink address.
                        Console.WriteLine($"- Sheet: \"{sheet.Name}\", Address: \"{link.Address}\"");
                    }
                }

                if (!anyHyperlinks)
                {
                    Console.WriteLine("  (none)");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                // Create a new workbook.
                Workbook wb = new Workbook();

                // Access the first worksheet.
                Worksheet ws = wb.Worksheets[0];

                // Add a hyperlink to cell A1.
                ws.Hyperlinks.Add("A1", 1, 1, "https://www.aspose.com");

                // Set the LinksUpToDate property to true.
                wb.BuiltInDocumentProperties.LinksUpToDate = true;

                // Save the workbook.
                wb.Save(path, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
