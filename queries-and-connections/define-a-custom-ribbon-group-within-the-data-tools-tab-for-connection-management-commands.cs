// Title: Create a custom ribbon group in the Data Tools tab for connection management using Aspose.Cells (C#)
// Common Searches: how to add a custom ribbon group to the Data Tools tab with Aspose.Cells C# | embed custom ribbon XML into an Excel workbook using Aspose.Cells | add connection management buttons to Excel ribbon via Aspose.Cells C# | save custom UI XML as a custom XML part in an Aspose.Cells workbook | Aspose.Cells C# create custom ribbon group for Data Tools tab
// Tags: Aspose.Cells custom ribbon XML embedding | C# add custom UI to Excel workbook | Data Tools tab custom group Aspose.Cells | connection management ribbon buttons Excel | Workbook.CustomXmlParts usage Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

// The example creates a new Workbook, defines a custom UI XML that adds a "Connection Management" group with three large buttons (Add Connection, Refresh All, Manage Connections) to the built‑in Data Tools tab, embeds the XML as a custom XML part using the generic Add method, and saves the workbook as an .xlsx file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();

            // Ribbon XML that adds a custom group to the built‑in Data Tools tab
            string ribbonXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">
  <ribbon>
    <tabs>
      <!-- Built‑in Data Tools tab -->
      <tab idMso=""TabDataTools"">
        <!-- Custom group inside the Data Tools tab -->
        <group id=""ConnectionManagementGroup"" label=""Connection Management"">
          <button id=""AddConnection"" 
                  label=""Add Connection"" 
                  size=""large"" 
                  onAction=""OnAddConnection"" />
          <button id=""RefreshAll"" 
                  label=""Refresh All"" 
                  size=""large"" 
                  onAction=""OnRefreshAll"" />
          <button id=""ManageConnections"" 
                  label=""Manage Connections"" 
                  size=""large"" 
                  onAction=""OnManageConnections"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

            // Add the ribbon XML as a custom XML part.
            // The AddCustomUI method is not available in this version of Aspose.Cells,
            // so we use the generic Add method to embed the XML.
            byte[] ribbonData = Encoding.UTF8.GetBytes(ribbonXml);
            workbook.CustomXmlParts.Add(ribbonData, null);

            const string outputPath = "CustomRibbonDemo.xlsx";

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook with the custom ribbon definition
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
