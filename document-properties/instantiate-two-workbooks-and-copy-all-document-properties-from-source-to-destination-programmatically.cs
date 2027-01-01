// Title: Copy built‑in and custom document properties from one Excel workbook to another using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy built‑in document properties from one workbook to another | How to transfer custom Excel properties with Aspose.Cells in .NET | Programmatically duplicate workbook metadata using Aspose.Cells for .NET | Copy all document properties between two .xlsx files using Aspose.Cells C# | Sample code to copy Excel file properties with Aspose.Cells API
// Tags: Aspose.Cells built‑in property cloning C# | Aspose.Cells custom property synchronization | Excel workbook metadata migration Aspose.Cells | .NET copy workbook properties Aspose.Cells | Aspose.Cells document property transfer example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace CopyDocumentPropertiesDemo
{
    // The C# example loads a source .xlsx workbook (or creates one with sample built‑in and custom properties), creates an empty destination workbook, copies every built‑in property by assigning values, copies each custom property by updating existing entries or adding new ones, and saves the destination file, demonstrating how to migrate all document metadata with Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source and destination workbooks.
            // Adjust these paths as needed for your environment.
            string sourcePath = "source.xlsx";
            string destinationPath = "destination.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Load an existing source workbook or create a new one.
                // ------------------------------------------------------------
                Workbook sourceWorkbook;

                if (File.Exists(sourcePath))
                {
                    sourceWorkbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded source workbook from \"{sourcePath}\".");
                }
                else
                {
                    sourceWorkbook = new Workbook();

                    // Set a few built‑in properties for demonstration.
                    sourceWorkbook.Worksheets.BuiltInDocumentProperties["Title"].Value = "Demo Document";
                    sourceWorkbook.Worksheets.BuiltInDocumentProperties["Author"].Value = "Jane Doe";
                    sourceWorkbook.Worksheets.BuiltInDocumentProperties["CreatedDate"].Value = DateTime.Now;

                    // Add some custom properties.
                    sourceWorkbook.Worksheets.CustomDocumentProperties.Add("ProjectId", 12345);
                    sourceWorkbook.Worksheets.CustomDocumentProperties.Add("Reviewed", false);
                    sourceWorkbook.Worksheets.CustomDocumentProperties.Add("Notes", "Initial draft");

                    // Save the source workbook so we can see the result.
                    sourceWorkbook.Save(sourcePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Created a new source workbook and saved to \"{sourcePath}\".");
                }

                // ------------------------------------------------------------
                // 2. Create an empty destination workbook.
                // ------------------------------------------------------------
                Workbook destWorkbook = new Workbook();
                Console.WriteLine("Created an empty destination workbook.");

                // ------------------------------------------------------------
                // 3. Copy Built‑in Document Properties.
                // ------------------------------------------------------------
                BuiltInDocumentPropertyCollection srcBuiltIn = sourceWorkbook.Worksheets.BuiltInDocumentProperties;
                BuiltInDocumentPropertyCollection dstBuiltIn = destWorkbook.Worksheets.BuiltInDocumentProperties;

                foreach (DocumentProperty srcProp in srcBuiltIn)
                {
                    // The destination collection already contains the same set of built‑in properties,
                    // so we can simply assign the value.
                    dstBuiltIn[srcProp.Name].Value = srcProp.Value;
                    Console.WriteLine($"Copied built‑in property \"{srcProp.Name}\" = \"{srcProp.Value}\"");
                }

                // ------------------------------------------------------------
                // 4. Copy Custom Document Properties.
                // ------------------------------------------------------------
                CustomDocumentPropertyCollection srcCustom = sourceWorkbook.Worksheets.CustomDocumentProperties;
                CustomDocumentPropertyCollection dstCustom = destWorkbook.Worksheets.CustomDocumentProperties;

                foreach (DocumentProperty srcProp in srcCustom)
                {
                    if (dstCustom.Contains(srcProp.Name))
                    {
                        // Update existing property.
                        dstCustom[srcProp.Name].Value = srcProp.Value;
                        Console.WriteLine($"Updated custom property \"{srcProp.Name}\" = \"{srcProp.Value}\"");
                    }
                    else
                    {
                        // Add new property. Convert value to string to match the available overload.
                        string valueAsString = srcProp.Value?.ToString() ?? string.Empty;
                        dstCustom.Add(srcProp.Name, valueAsString);
                        Console.WriteLine($"Added custom property \"{srcProp.Name}\" = \"{valueAsString}\"");
                    }
                }

                // ------------------------------------------------------------
                // 5. Save the destination workbook.
                // ------------------------------------------------------------
                destWorkbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"All properties copied successfully. Destination saved to \"{destinationPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while copying document properties:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
