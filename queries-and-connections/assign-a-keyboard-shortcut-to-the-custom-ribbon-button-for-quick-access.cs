// Title: Assign Alt+K KeyTip shortcut to a custom ribbon button in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to add a KeyTip to a custom ribbon button with Aspose.Cells C# | Aspose.Cells example for creating custom UI XML that includes a keyboard shortcut | C# code to assign Alt+K shortcut to a custom ribbon button in an Excel file | add a custom ribbon tab and button with a shortcut using Aspose.Cells for .NET | remove existing customUI part and insert new one with KeyTip in Aspose.Cells workbook
// Tags: add custom UI XML Aspose.Cells | assign KeyTip to ribbon button C# | custom ribbon button shortcut Aspose.Cells | modify workbook custom XML part .NET | save workbook with custom ribbon Alt+K

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup; // Required for CustomXmlPart

namespace AsposeCellsCustomRibbonShortcut
{
    // The example loads or creates an Excel workbook, builds custom UI XML that inserts a new ribbon tab with a large button labeled "My Action" and assigns it the KeyTip "K" (Alt+K), removes any existing custom UI part named "customUI", adds the new custom UI part containing the XML, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare input and output file paths.
            // -----------------------------------------------------------------
            string inputPath = "input.xlsx";   // Replace with an existing workbook if desired.
            string outputPath = "output_with_shortcut.xlsx";

            // -----------------------------------------------------------------
            // 2. Load an existing workbook or create a new one if the file does not exist.
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    workbook.Worksheets[0].Name = "Sheet1";
                    Console.WriteLine("Created a new workbook because the input file was not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading/creating workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Define the custom UI XML that adds a ribbon button with a keyboard shortcut (KeyTip).
            // -----------------------------------------------------------------
            string customUiXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <!-- Insert a new tab after the built‑in Home tab -->
      <tab idMso=""TabHome"" insertAfterMso=""TabHome"">
        <group id=""MyCustomGroup"" label=""My Tools"">
          <!-- The button will be triggered by Alt+K (KeyTip = ""K"") -->
          <button id=""MyCustomButton""
                  label=""My Action""
                  size=""large""
                  onAction=""OnMyButtonClick""
                  keyTip=""K""/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

            // -----------------------------------------------------------------
            // 4. Remove any existing custom UI part named "customUI" to avoid duplicates.
            // -----------------------------------------------------------------
            try
            {
                for (int i = workbook.CustomXmlParts.Count - 1; i >= 0; i--)
                {
                    CustomXmlPart part = workbook.CustomXmlParts[i];
                    if (part.ID != null && part.ID.Equals("customUI", StringComparison.OrdinalIgnoreCase))
                    {
                        workbook.CustomXmlParts.RemoveAt(i);
                        Console.WriteLine("Removed existing custom UI part.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while cleaning existing custom UI parts: {ex.Message}");
                // Continue – removal is not critical.
            }

            // -----------------------------------------------------------------
            // 5. Add the new custom UI part.
            // -----------------------------------------------------------------
            try
            {
                // Add the XML as a custom part (data bytes, no schema).
                int partIndex = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(customUiXml), null);
                CustomXmlPart newPart = workbook.CustomXmlParts[partIndex];
                newPart.ID = "customUI";

                Console.WriteLine("Added custom UI XML with a ribbon button and KeyTip.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to add custom UI part: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook.
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
                Console.WriteLine("The ribbon button can be accessed quickly using Alt+K in Excel.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
