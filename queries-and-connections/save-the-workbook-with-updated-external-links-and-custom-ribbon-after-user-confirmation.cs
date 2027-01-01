using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.WebExtensions;

namespace UpdateWorkbookWithExternalLinksAndRibbon
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // 1. Update all external links in the workbook
                // ------------------------------------------------------------
                ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;
                if (externalLinks != null && externalLinks.Count > 0)
                {
                    Console.WriteLine($"Found {externalLinks.Count} external link(s). Updating them...");

                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        // The DataSource property holds the external file reference (e.g., "source.xlsx")
                        string originalSource = externalLinks[i].DataSource;
                        // Example update – prepend "updated_" to the file name.
                        // In a real scenario you would supply the actual new path.
                        string updatedSource = Path.Combine(
                            Path.GetDirectoryName(originalSource) ?? string.Empty,
                            "updated_" + Path.GetFileName(originalSource));

                        externalLinks[i].DataSource = updatedSource;

                        Console.WriteLine($"  Link {i + 1}: \"{originalSource}\" => \"{updatedSource}\"");
                    }
                }
                else
                {
                    Console.WriteLine("No external links were found in the workbook.");
                }

                // ------------------------------------------------------------
                // 2. Add a custom Ribbon (Office UI) to the workbook
                // ------------------------------------------------------------
                // The Ribbon UI is defined by an XML string that follows the Office Open XML customUI schema.
                string customUiXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">
  <ribbon>
    <tabs>
      <tab id=""customTab"" label=""My Custom Tab"">
        <group id=""customGroup"" label=""My Group"">
          <button id=""customButton"" label=""Say Hello"" size=""large"" onAction=""OnCustomButtonClick""/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

                // Use reflection to add the custom UI only if the WebExtensionCollection API is available.
                var extProp = workbook.GetType().GetProperty("WebExtensionCollection");
                if (extProp != null)
                {
                    var extCollection = extProp.GetValue(workbook);
                    var addMethod = extCollection?.GetType().GetMethod(
                        "Add",
                        new[] { typeof(string), typeof(string), typeof(string) });

                    if (addMethod != null)
                    {
                        addMethod.Invoke(extCollection, new object[] { "customUI", "customUI.xml", customUiXml });
                        Console.WriteLine("Custom Ribbon UI has been added to the workbook.");
                    }
                    else
                    {
                        Console.WriteLine("Add method not found on WebExtensionCollection. Skipping custom ribbon addition.");
                    }
                }
                else
                {
                    Console.WriteLine("WebExtensionCollection API not available in this Aspose.Cells version. Skipping custom ribbon addition.");
                }

                // ------------------------------------------------------------
                // 3. Ask the user for confirmation before saving
                // ------------------------------------------------------------
                Console.WriteLine();
                Console.Write("Do you want to save the workbook with the updated external links and custom ribbon? (y/n): ");
                string response = Console.ReadLine()?.Trim().ToLowerInvariant();

                if (response == "y" || response == "yes")
                {
                    // Save the workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                else
                {
                    Console.WriteLine("Operation cancelled by the user. No file was saved.");
                }

                // Clean up
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}