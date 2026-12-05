// Title: C# utility to read custom document properties from an XLSX workbook and write them into a "Metadata" worksheet using Aspose.Cells
// Common Searches: how to list custom document properties of an Excel workbook in a new sheet using Aspose.Cells C# | Aspose.Cells C# create a Metadata worksheet that contains custom property names and values | extract custom Excel properties and save them to a worksheet programmatically with Aspose.Cells | C# read custom document properties from .xlsx and write them to a sheet named Metadata | using Aspose.Cells to export workbook custom properties to a table in Excel
// Tags: read custom document properties Aspose.Cells | write property name and value to worksheet Aspose.Cells | create or replace Metadata sheet Excel C# | auto fit columns after populating data Aspose.Cells | save workbook as Xlsx using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace MetadataExtractor
{
    // The example validates command‑line arguments, loads the specified XLSX file with Aspose.Cells, retrieves all custom document properties, creates (or clears) a worksheet named "Metadata", writes each property's name and value into two columns with headers, auto‑fits the columns for readability, and saves the updated workbook to the output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: MetadataExtractor <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length == 2
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty,
                               "Metadata_" + Path.GetFileName(inputPath));

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access custom document properties
                CustomDocumentPropertyCollection customProps = workbook.CustomDocumentProperties;

                // Get or create the "Metadata" worksheet
                Worksheet metaSheet = GetOrCreateMetadataWorksheet(workbook);

                // Write headers
                metaSheet.Cells["A1"].PutValue("Property Name");
                metaSheet.Cells["B1"].PutValue("Property Value");

                // Write each custom property
                int row = 2;
                foreach (DocumentProperty prop in customProps)
                {
                    metaSheet.Cells[row, 0].PutValue(prop.Name);
                    metaSheet.Cells[row, 1].PutValue(prop.Value?.ToString() ?? string.Empty);
                    row++;
                }

                // Adjust column widths for readability
                metaSheet.AutoFitColumns();

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Metadata worksheet successfully written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Worksheet GetOrCreateMetadataWorksheet(Workbook workbook)
        {
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (string.Equals(ws.Name, "Metadata", StringComparison.OrdinalIgnoreCase))
                {
                    ws.Cells.Clear();
                    return ws;
                }
            }

            int index = workbook.Worksheets.Add();
            Worksheet newWs = workbook.Worksheets[index];
            newWs.Name = "Metadata";
            return newWs;
        }
    }
}
