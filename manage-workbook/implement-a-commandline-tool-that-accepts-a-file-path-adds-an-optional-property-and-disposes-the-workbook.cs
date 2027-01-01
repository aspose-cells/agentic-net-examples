// Title: Create a C# command‑line utility with Aspose.Cells to open an Excel workbook, optionally set a built‑in boolean property (ScaleCrop or LinksUpToDate), save changes, and ensure proper disposal
// Common Searches: c# aspose.cells command line tool to set ScaleCrop property in an existing Excel file | how to update LinksUpToDate built‑in document property using Aspose.Cells from a console application | asp.net core console app that opens an .xlsx, modifies a boolean workbook property and disposes the workbook | using Aspose.Cells Workbook.Dispose in a C# CLI after saving changes | command line script for setting built‑in document properties in Excel with Aspose.Cells C#
// Tags: Aspose.Cells built‑in boolean property manipulation | C# console workbook property setter Aspose.Cells | Excel workbook property update via Aspose.Cells CLI | using block workbook disposal Aspose.Cells C# | command line Excel property editor Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsCommandLineTool
{
    // This example demonstrates a C# console program that accepts an Excel file path, optionally a built‑in document property name (ScaleCrop or LinksUpToDate) and a Boolean value, opens the workbook inside a using block with Aspose.Cells, applies the property change, saves the file, and guarantees the workbook is disposed, providing clear usage messages and error handling.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Error: No file path supplied.");
                Console.WriteLine("Usage: AsposeCellsCommandLineTool.exe <excelFilePath> [propertyName] [propertyValue]");
                return;
            }

            string filePath = args[0];

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found – \"{filePath}\"");
                return;
            }

            // Optional property handling
            string propertyName = null;
            bool propertyValue = true; // default when value omitted

            if (args.Length >= 2)
            {
                propertyName = args[1];
                if (args.Length >= 3)
                {
                    if (!bool.TryParse(args[2], out propertyValue))
                    {
                        Console.WriteLine($"Warning: Unable to parse property value \"{args[2]}\", defaulting to true.");
                        propertyValue = true;
                    }
                }
            }

            try
            {
                // Open workbook inside a using block to guarantee disposal
                using (Workbook workbook = new Workbook(filePath))
                {
                    Console.WriteLine($"Workbook \"{filePath}\" loaded successfully.");

                    if (!string.IsNullOrEmpty(propertyName))
                    {
                        SetBuiltInProperty(workbook, propertyName, propertyValue);
                        // Save changes back to the same file (overwrite)
                        workbook.Save(filePath);
                        Console.WriteLine($"Property \"{propertyName}\" set to \"{propertyValue}\" and workbook saved.");
                    }
                    else
                    {
                        Console.WriteLine("No property specified – workbook opened and will be disposed without changes.");
                    }
                } // Workbook disposed here

                Console.WriteLine("Workbook disposed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Sets a supported built‑in document property on the workbook.
        /// Currently supports: ScaleCrop, LinksUpToDate.
        /// </summary>
        /// <param name="workbook">The workbook instance.</param>
        /// <param name="propertyName">Name of the property (case‑insensitive).</param>
        /// <param name="value">Boolean value to assign.</param>
        private static void SetBuiltInProperty(Workbook workbook, string propertyName, bool value)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrWhiteSpace(propertyName)) throw new ArgumentException("Property name cannot be empty.", nameof(propertyName));

            BuiltInDocumentPropertyCollection props = workbook.BuiltInDocumentProperties;
            string normalized = propertyName.Trim().ToLowerInvariant();

            switch (normalized)
            {
                case "scalecrop":
                    // ScaleCrop is a bool property indicating thumbnail display mode
                    props.ScaleCrop = value;
                    Console.WriteLine($"BuiltInDocumentProperties.ScaleCrop set to {value}.");
                    break;

                case "linksuptodate":
                    // LinksUpToDate indicates whether hyperlinks are current
                    props.LinksUpToDate = value;
                    Console.WriteLine($"BuiltInDocumentProperties.LinksUpToDate set to {value}.");
                    break;

                default:
                    Console.WriteLine($"Warning: Property \"{propertyName}\" is not supported by this tool. No changes applied.");
                    break;
            }
        }
    }
}
