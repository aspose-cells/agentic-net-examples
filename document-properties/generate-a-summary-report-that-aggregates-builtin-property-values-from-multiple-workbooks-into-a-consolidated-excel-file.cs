// Title: Create a consolidated Excel report of built‑in document properties from multiple workbooks using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# read built‑in document properties from all Excel files in a folder and export to a summary workbook | How to generate a metadata summary spreadsheet for multiple .xlsx files with Aspose.Cells .NET | C# code to aggregate author, title, and other built‑in properties from several Excel workbooks into one report | Using Aspose.Cells to list workbook built‑in properties across a directory of Excel files | Create an Excel file that lists file name and built‑in properties for each workbook using Aspose.Cells in C#
// Tags: read built-in document properties Aspose.Cells | aggregate workbook metadata to summary Excel | generate property report for multiple .xlsx files | auto-fit columns Aspose.Cells summary workbook | process Excel files in directory C# Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace BuiltInPropertiesAggregator
{
    // The example scans a given folder for Excel workbooks, opens each file with Aspose.Cells, extracts all built‑in document properties, and writes them into a new summary workbook. The first column contains the source file name, subsequent columns are dynamically created from the property names discovered in the first workbook, and missing values are left blank. Columns are auto‑fitted for readability, and the consolidated report is saved as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input folder and output file from command‑line arguments or use defaults.
            string inputFolder = args.Length > 0 ? args[0] : "InputWorkbooks";
            string outputFile = args.Length > 1 ? args[1] : "BuiltInPropertiesSummary.xlsx";

            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            // Supported Excel extensions.
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".csv" };
            string[] files = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            List<string> workbookFiles = new List<string>();
            foreach (var f in files)
            {
                if (Array.Exists(extensions, e => e.Equals(Path.GetExtension(f), StringComparison.OrdinalIgnoreCase)))
                {
                    workbookFiles.Add(f);
                }
            }

            if (workbookFiles.Count == 0)
            {
                Console.Error.WriteLine($"Error: No workbook files found in \"{inputFolder}\".");
                return;
            }

            // Prepare the summary workbook.
            Workbook summaryWb = new Workbook();
            Worksheet summaryWs = summaryWb.Worksheets[0];
            summaryWs.Name = "Summary";

            // Header row will be written after we know which built‑in properties exist.
            int headerRow = 0;
            int fileNameCol = 0;

            // This list will hold the names of built‑in properties (e.g., Author, Title, etc.).
            List<string> propertyNames = null;

            // Write the first column header.
            summaryWs.Cells[headerRow, fileNameCol].PutValue("FileName");

            int currentRow = 1; // Data starts from the second row.

            foreach (var filePath in workbookFiles)
            {
                try
                {
                    using (Workbook wb = new Workbook(filePath))
                    {
                        BuiltInDocumentPropertyCollection builtInProps = wb.BuiltInDocumentProperties;

                        // Initialise propertyNames on the first successful workbook.
                        if (propertyNames == null)
                        {
                            propertyNames = new List<string>();
                            foreach (DocumentProperty prop in builtInProps)
                            {
                                propertyNames.Add(prop.Name);
                            }

                            // Write property names as column headers.
                            for (int i = 0; i < propertyNames.Count; i++)
                            {
                                summaryWs.Cells[headerRow, fileNameCol + 1 + i].PutValue(propertyNames[i]);
                            }
                        }

                        // Write file name.
                        summaryWs.Cells[currentRow, fileNameCol].PutValue(Path.GetFileName(filePath));

                        // Write each property value.
                        for (int i = 0; i < propertyNames.Count; i++)
                        {
                            string propName = propertyNames[i];
                            // Some built‑in properties may be missing; handle gracefully.
                            if (builtInProps.Contains(propName))
                            {
                                object value = builtInProps[propName].Value;
                                summaryWs.Cells[currentRow, fileNameCol + 1 + i].PutValue(value?.ToString() ?? string.Empty);
                            }
                            else
                            {
                                summaryWs.Cells[currentRow, fileNameCol + 1 + i].PutValue(string.Empty);
                            }
                        }

                        currentRow++;
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to process \"{filePath}\": {ex.Message}");
                    // Continue with the next file.
                }
            }

            // Auto‑fit all columns for better readability.
            summaryWs.AutoFitColumns();

            try
            {
                summaryWb.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Summary workbook saved successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to save summary workbook: {ex.Message}");
            }
        }
    }
}
