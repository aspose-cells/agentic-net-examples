// Title: How to update Aspose.Cells workbook AbsolutePath and refresh external links after moving the linked file in C#
// Common Searches: C# Aspose.Cells set AbsolutePath for workbook after external file is moved | Refresh external links in Aspose.Cells when source workbook location changes | Programmatically update external link path in Aspose.Cells without UI | Recalculate formulas after moving linked Excel file using Aspose.Cells | Export workbook after correcting external link paths with Aspose.Cells
// Tags: Aspose.Cells update external link path | C# workbook AbsolutePath property | refresh linked data source Aspose.Cells | move external workbook Aspose.Cells | export workbook after external link update

using System;
using System.IO;
using Aspose.Cells;

namespace CustomRibbonExternalLinkDemo
{
    // The example creates an external workbook, links it from a main workbook using a formula, moves the external file to a new folder, sets the main workbook's AbsolutePath to the new location, refreshes the linked data source, recalculates formulas, and finally exports the updated workbook—all using Aspose.Cells in C# without any UI components.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the demonstration files
            string baseDir = Path.Combine(Directory.GetCurrentDirectory(), "DemoFiles");
            string originalExternalPath = Path.Combine(baseDir, "ExternalWorkbook.xlsx");
            string movedExternalPath = Path.Combine(baseDir, "MovedExternalWorkbook.xlsx");
            string mainWorkbookPath = Path.Combine(baseDir, "MainWorkbook.xlsx");
            string exportedPath = Path.Combine(baseDir, "ExportedFromWorkbook.xlsx");

            try
            {
                // Ensure the demo directory exists
                Directory.CreateDirectory(baseDir);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create demo directory: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 1. Create the external workbook that will be linked to
            // ------------------------------------------------------------
            Workbook externalWb = null;
            try
            {
                externalWb = new Workbook();
                Worksheet extSheet = externalWb.Worksheets[0];
                extSheet.Name = "DataSheet";
                extSheet.Cells["A1"].PutValue("External Value");
                extSheet.Cells["A2"].PutValue(12345);
                externalWb.Save(originalExternalPath);
                Console.WriteLine($"External workbook created at: {originalExternalPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error creating external workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 2. Create the main workbook and add an external link
            // ------------------------------------------------------------
            Workbook mainWb = null;
            try
            {
                mainWb = new Workbook();
                Worksheet mainSheet = mainWb.Worksheets[0];
                mainSheet.Name = "MainSheet";

                // Add a formula that references the external workbook (file name only)
                mainSheet.Cells["A1"].Formula = "='[ExternalWorkbook.xlsx]DataSheet'!A1";

                // Register the external link (DataSource = file name, not full path)
                mainWb.Worksheets.ExternalLinks.Add("ExternalWorkbook.xlsx", new string[] { "DataSheet!A1" });
                Console.WriteLine("External link added to main workbook (DataSource = ExternalWorkbook.xlsx).");

                // Save the main workbook for the first time
                mainWb.Save(mainWorkbookPath);
                Console.WriteLine($"Main workbook saved at: {mainWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error creating main workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 3. Simulate moving the external workbook to a new location
            // ------------------------------------------------------------
            try
            {
                File.Copy(originalExternalPath, movedExternalPath, overwrite: true);
                Console.WriteLine($"External workbook copied to new location: {movedExternalPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error copying external workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 4. Update the external link path inside the main workbook
            // ------------------------------------------------------------
            try
            {
                // Set AbsolutePath to the directory that now contains the moved external file.
                mainWb.AbsolutePath = Path.GetDirectoryName(movedExternalPath);
                Console.WriteLine($"Workbook.AbsolutePath set to: {mainWb.AbsolutePath}");

                // Save the workbook after path adjustment
                mainWb.Save(mainWorkbookPath);
                Console.WriteLine("Main workbook saved after updating AbsolutePath.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error updating AbsolutePath: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 5. Verify that the external data can be refreshed
            // ------------------------------------------------------------
            Workbook movedExternalWb = null;
            try
            {
                if (!File.Exists(movedExternalPath))
                {
                    Console.Error.WriteLine("Moved external workbook not found.");
                    return;
                }

                movedExternalWb = new Workbook(movedExternalPath);
                mainWb.UpdateLinkedDataSource(new Workbook[] { movedExternalWb });
                mainWb.CalculateFormula();

                // Retrieve the updated value
                string updatedValue = mainWb.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine($"After UpdateLinkedDataSource, value in A1: {updatedValue}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error refreshing external data: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 6. Load the main workbook and export to a new file (no UI component)
            // ------------------------------------------------------------
            try
            {
                if (!File.Exists(mainWorkbookPath))
                {
                    Console.Error.WriteLine("Main workbook not found for export.");
                    return;
                }

                // Load the workbook using Aspose.Cells (no GridDesktop UI)
                Workbook loadedWb = new Workbook(mainWorkbookPath);
                loadedWb.Save(exportedPath);
                Console.WriteLine($"Workbook exported to: {exportedPath}");
                loadedWb.Dispose();
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error exporting workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 7. Clean up objects
            // ------------------------------------------------------------
            try
            {
                externalWb?.Dispose();
                movedExternalWb?.Dispose();
                mainWb?.Dispose();
                Console.WriteLine("Demo completed successfully. Verify the exported file and console output for correctness.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error during cleanup: {ex.Message}");
            }
        }
    }
}
