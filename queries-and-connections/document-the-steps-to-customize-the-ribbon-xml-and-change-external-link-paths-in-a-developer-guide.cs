// Title: How to embed custom Ribbon XML and redirect external link paths in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add custom UI ribbon XML to existing .xlsx file | Change external link DataSource paths in a workbook with Aspose.Cells .NET | Programmatically insert a CustomXmlPart into an Excel workbook using Aspose.Cells | Redirect all external links to a new folder in an Excel file via Aspose.Cells C# | Save a modified workbook after adding custom ribbon UI with Aspose.Cells
// Tags: custom ribbon xml injection Aspose.Cells | customxmlpart addition workbook C# | external link datasource update Aspose.Cells | external links path redirection Excel | save workbook after UI customization Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace DeveloperGuideDemo
{
    // The example demonstrates loading an existing workbook, injecting a custom Ribbon UI definition as a UTF‑8 CustomXmlPart, iterating through each external link to replace its DataSource with a new base directory, and finally saving the updated workbook as ModifiedWorkbook.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare input workbook
            // -----------------------------------------------------------------
            string inputPath = Path.Combine(Environment.CurrentDirectory, "InputWorkbook.xlsx");
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the workbook from file
                workbook = new Workbook(inputPath);
                Console.WriteLine("Workbook loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Add custom Ribbon XML
            // -----------------------------------------------------------------
            string ribbonXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">
  <ribbon>
    <tabs>
      <tab id=""customTab"" label=""My Custom Tab"">
        <group id=""customGroup"" label=""Demo Group"">
          <button id=""customButton"" label=""Say Hello"" size=""large"" onAction=""OnHelloButtonClick"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
  <commands>
    <command idMso=""FileSave"" />
  </commands>
</customUI>";

            try
            {
                // Convert XML string to UTF‑8 bytes and add as a custom XML part.
                byte[] xmlBytes = Encoding.UTF8.GetBytes(ribbonXml);
                // The first parameter (schemaData) can be null when not providing a schema.
                int partIndex = workbook.CustomXmlParts.Add(null, xmlBytes);
                Console.WriteLine($"Custom Ribbon XML added as CustomXmlPart index {partIndex}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to add Ribbon XML: {ex.Message}");
                // Continue – the rest of the demo can still run.
            }

            // -----------------------------------------------------------------
            // 3. Update external link paths
            // -----------------------------------------------------------------
            string newBaseDirectory = Path.Combine(Environment.CurrentDirectory, "ExternalLinks");
            if (!Directory.Exists(newBaseDirectory))
            {
                Directory.CreateDirectory(newBaseDirectory);
                Console.WriteLine($"Created new base directory for external links: {newBaseDirectory}");
            }

            try
            {
                ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;
                if (externalLinks.Count == 0)
                {
                    Console.WriteLine("No external links found in the workbook.");
                }
                else
                {
                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        ExternalLink link = externalLinks[i];
                        string oldPath = link.DataSource ?? string.Empty;
                        string fileName = Path.GetFileName(oldPath);
                        string newPath = Path.Combine(newBaseDirectory, fileName);

                        // Update the DataSource property
                        link.DataSource = newPath;
                        Console.WriteLine($"External link #{i + 1} updated:");
                        Console.WriteLine($"  Old path: {oldPath}");
                        Console.WriteLine($"  New path: {newPath}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while updating external links: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 4. Save the modified workbook
            // -----------------------------------------------------------------
            string outputPath = Path.Combine(Environment.CurrentDirectory, "ModifiedWorkbook.xlsx");
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 5. Clean up
            // -----------------------------------------------------------------
            workbook?.Dispose();
            Console.WriteLine("Demo completed.");
        }
    }
}
