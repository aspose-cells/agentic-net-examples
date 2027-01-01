// Title: How to hide the built‑in Data tab in Excel’s ribbon using Aspose.Cells for .NET (C#)
// Common Searches: C# code to hide Excel Data tab with Aspose.Cells custom UI XML | Add customUI part to workbook to disable ribbon tabs using Aspose.Cells .NET | Programmatically remove the Data ribbon tab in an XLSX file with Aspose.Cells | Aspose.Cells example for hiding built‑in TabData in Excel ribbon | Disable default Excel ribbon tabs via custom XML parts in C#
// Tags: Aspose.Cells custom UI XML integration | Excel ribbon tab visibility control via custom XML | programmatic ribbon customization with Aspose.Cells | XLSX workbook custom XML parts .NET | disable built‑in Excel ribbon tabs using Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace DisableDataTabInRibbon
{
    // The sample loads or creates an XLSX workbook, creates a customUI XML snippet that sets the built‑in TabData visibility to false, adds this XML as a custom XML part named "customUI" with Aspose.Cells, and saves the file, resulting in the Data tab being hidden in the Excel ribbon.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string sourcePath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook because the source file was not found.");
                }

                // XML that hides the default "Data" tab in the ribbon
                string customUiXml = @"
<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'>
  <ribbon>
    <tabs>
      <tab idMso='TabData' visible='false' />
    </tabs>
  </ribbon>
</customUI>";

                // Convert XML and part name to UTF‑8 byte arrays (required by Add method)
                byte[] customUiBytes = Encoding.UTF8.GetBytes(customUiXml);
                byte[] partNameBytes = Encoding.UTF8.GetBytes("customUI");

                // Add the custom UI part to the workbook (name first, then content)
                int partIndex = workbook.CustomXmlParts.Add(partNameBytes, customUiBytes);
                Console.WriteLine($"Custom UI XML part added at index {partIndex}.");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with the \"Data\" tab disabled to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while disabling the Data tab:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
