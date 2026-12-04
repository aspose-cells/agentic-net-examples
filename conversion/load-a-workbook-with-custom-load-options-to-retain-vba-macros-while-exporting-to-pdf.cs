// Title: Load an .xlsm workbook with VBA macros and export it to PDF/A‑1b using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load macro‑enabled .xlsm workbook and save as PDF/A-1b | How to keep VBA macros when converting an Excel .xlsm file to PDF with Aspose.Cells | C# code to export macro‑enabled Excel workbook to PDF using PdfSaveOptions | Retain VBA modules while saving .xlsm to PDF with Aspose.Cells .NET | Export Excel macro workbook to PDF without losing VBA using Aspose.Cells
// Tags: Aspose.Cells load .xlsm with VBA | PdfSaveOptions PDF/A-1b export C# | Excel workbook PDF conversion with VBA retention | VbaProject module handling Aspose.Cells | C# Excel to PDF conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.Rendering;

namespace AsposeCellsVbaPdfExport
{
    // The example creates a macro‑enabled .xlsm workbook (if missing), loads it with Aspose.Cells (which automatically preserves VBA modules), verifies the presence of VBA modules, and then exports the workbook to a PDF/A‑1b file using PdfSaveOptions. Finally, it re‑saves the workbook as .xlsm to demonstrate that the VBA macros remain intact.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the sample files
            string macroWorkbookPath = "MacroWorkbook.xlsm";
            string pdfOutputPath = "MacroWorkbook.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a macro‑enabled workbook if it does not already exist
                // ------------------------------------------------------------
                if (!File.Exists(macroWorkbookPath))
                {
                    var wbCreate = new Workbook();
                    var ws = wbCreate.Worksheets[0];
                    ws.Cells["A1"].PutValue("Hello from VBA!");

                    // Add a standard VBA module with a simple macro
                    VbaProject vbaProject = wbCreate.VbaProject;
                    // Use Class type if Standard is unavailable in this version
                    int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "Module1");
                    VbaModule vbaModule = vbaProject.Modules[moduleIndex];
                    vbaModule.Codes = @"
Sub ShowMessage()
    MsgBox ""This is a macro embedded in the workbook.""
End Sub";

                    // Save as a macro‑enabled workbook
                    wbCreate.Save(macroWorkbookPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Created macro‑enabled workbook: {macroWorkbookPath}");
                }

                // ------------------------------------------------------------
                // 2. Load the workbook (VBA macros are retained by default for .xlsm)
                // ------------------------------------------------------------
                if (!File.Exists(macroWorkbookPath))
                {
                    throw new FileNotFoundException($"The workbook '{macroWorkbookPath}' was not found.");
                }

                Workbook wb = new Workbook(macroWorkbookPath);
                Console.WriteLine("Workbook loaded with VBA retained.");

                // Verify that VBA modules are present
                if (wb.VbaProject != null && wb.VbaProject.Modules.Count > 0)
                {
                    Console.WriteLine($"VBA modules loaded: {wb.VbaProject.Modules.Count}");
                }
                else
                {
                    Console.WriteLine("Warning: No VBA modules were loaded.");
                }

                // ------------------------------------------------------------
                // 3. Export the workbook to PDF using PdfSaveOptions
                // ------------------------------------------------------------
                var pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = true
                };

                wb.Save(pdfOutputPath, pdfOptions);
                Console.WriteLine($"Workbook exported to PDF: {pdfOutputPath}");

                // ------------------------------------------------------------
                // 4. (Optional) Re‑save the workbook to confirm macros are still present
                // ------------------------------------------------------------
                string reSavedPath = "MacroWorkbook_Reloaded.xlsm";
                wb.Save(reSavedPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook re‑saved to verify macros: {reSavedPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
