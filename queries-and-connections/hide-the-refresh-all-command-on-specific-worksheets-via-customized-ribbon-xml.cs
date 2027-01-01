// Title: Disable the Excel Refresh All ribbon command on a specific worksheet using Aspose.Cells for .NET with custom Ribbon XML and VBA
// Common Searches: Aspose.Cells C# hide Refresh All ribbon button on a particular sheet | add custom UI XML to an XLSM workbook with Aspose.Cells to disable Refresh All | C# inject VBA callback for ribbon command visibility per worksheet using Aspose.Cells | how to create macro-enabled XLSM with custom ribbon XML in Aspose.Cells .NET | disable Excel Refresh All command on Sheet2 using Aspose.Cells custom XML part
// Tags: custom ribbon XML disable RefreshAll Aspose.Cells | VBA GetRefreshAllEnabled callback integration | macro-enabled XLSM generation Aspose.Cells | per-worksheet ribbon command control .NET | add custom XML part to workbook Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace HideRefreshAllCommand
{
    // The example creates a workbook with two sheets, adds a custom Ribbon XML part that references a GetRefreshAllEnabled VBA callback, injects a procedural VBA module implementing the callback to hide the Refresh All command on Sheet2 while keeping it visible elsewhere, and saves the file as a macro-enabled XLSM using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook with two worksheets.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Rename the default sheet to "Sheet1"
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                // Add a second sheet named "Sheet2"
                Worksheet sheet2 = workbook.Worksheets.Add("Sheet2");

                // (Optional) Put some data in the sheets so the file is not empty.
                sheet1.Cells["A1"].PutValue("Data on Sheet1");
                sheet2.Cells["A1"].PutValue("Data on Sheet2");

                // -----------------------------------------------------------------
                // 2. Add custom Ribbon XML that disables the built‑in "Refresh All"
                //    command. The XML uses a callback (GetRefreshAllEnabled) that will
                //    be implemented in VBA.
                // -----------------------------------------------------------------
                string customUIXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">
  <commands>
    <!-- Hide/disable the Refresh All command. The getEnabled callback
         will be called each time the ribbon is refreshed. -->
    <command idMso=""RefreshAll"" getEnabled=""GetRefreshAllEnabled""/>
  </commands>
</customUI>";

                // Add the custom UI part as a Custom XML Part.
                // The Add method requires the XML data as a byte array; schemaData can be null.
                workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(customUIXml), null);

                // -----------------------------------------------------------------
                // 3. Add a VBA module that implements the GetRefreshAllEnabled callback.
                // -----------------------------------------------------------------
                string vbaModuleCode = @"
Function GetRefreshAllEnabled(control As IRibbonControl) As Boolean
    Dim ws As Worksheet
    Set ws = Application.ActiveSheet
    If ws.Name = ""Sheet2"" Then
        GetRefreshAllEnabled = False   ' Hide/disable on Sheet2
    Else
        GetRefreshAllEnabled = True    ' Show on all other sheets
    End If
End Function
";

                // Add a procedural VBA module and set its code.
                int moduleIndex = workbook.VbaProject.Modules.Add(VbaModuleType.Procedural, "RibbonCallbacks");
                VbaModule vbaModule = workbook.VbaProject.Modules[moduleIndex];
                vbaModule.Codes = vbaModuleCode;

                // -----------------------------------------------------------------
                // 4. Save the workbook as a macro‑enabled file (XLSM).
                // -----------------------------------------------------------------
                string outputPath = "HideRefreshAllDemo.xlsm";

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel. The 'Refresh All' command will be disabled on Sheet2 and enabled on all other sheets.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
