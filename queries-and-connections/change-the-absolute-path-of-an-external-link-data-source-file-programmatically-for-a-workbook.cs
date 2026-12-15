// Title: How to change the absolute path of an external link in an Aspose.Cells workbook using C#
// Common Searches: how to update external link data source path in Aspose.Cells workbook using C# | change absolute path of external link with Aspose.Cells for .NET | programmatically modify external link file location in Excel workbook Aspose.Cells | Aspose.Cells update external link after moving source file
// Tags: ExternalLink.DataSource property assignment Aspose.Cells | setting Workbook.AbsolutePath for relocated data source | programmatic external data source relocation Aspose.Cells .NET | adjusting Excel external link after file move C# | Aspose.Cells external link path handling

using System;
using System.IO;
using Aspose.Cells;

namespace ChangeExternalLinkPathDemo
{
    // The example creates a source Excel file, adds an external link to it in a workbook, then moves the source file, updates the ExternalLink.DataSource with the new absolute path, optionally adjusts Workbook.AbsolutePath, saves the workbook, and reloads it to verify the link points to the new location.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a source workbook that contains an external link.
                // -----------------------------------------------------------------
                string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeExternalLinkDemo");
                Directory.CreateDirectory(tempFolder);

                // Path to the external data source file (initial location)
                string originalDataSourcePath = Path.Combine(tempFolder, "SourceData.xlsx");
                CreateSampleDataSource(originalDataSourcePath);

                // Create a workbook that links to the above data source
                string workbookWithLinkPath = Path.Combine(tempFolder, "WorkbookWithLink.xlsx");
                CreateWorkbookWithExternalLink(workbookWithLinkPath, originalDataSourcePath);

                // Ensure the workbook file exists before loading
                if (!File.Exists(workbookWithLinkPath))
                {
                    Console.WriteLine($"Workbook not found: {workbookWithLinkPath}");
                    return;
                }

                // -----------------------------------------------------------------
                // 2. Load the workbook and display the current external link path.
                // -----------------------------------------------------------------
                Workbook wb = new Workbook(workbookWithLinkPath);
                if (wb.Worksheets.ExternalLinks.Count == 0)
                {
                    Console.WriteLine("No external links found in the workbook.");
                    return;
                }

                ExternalLink externalLink = wb.Worksheets.ExternalLinks[0];
                Console.WriteLine("Original external link data source:");
                Console.WriteLine($"  DataSource : {externalLink.DataSource}");
                Console.WriteLine($"  AbsolutePath (Workbook) : {wb.AbsolutePath}");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // 3. Change the external link to a new absolute path.
                // -----------------------------------------------------------------
                // New location for the data source file (simulate moving the file)
                string newFolder = Path.Combine(tempFolder, "NewLocation");
                Directory.CreateDirectory(newFolder);
                string newDataSourcePath = Path.Combine(newFolder, "SourceData.xlsx");

                // Move the file to the new location
                if (File.Exists(originalDataSourcePath))
                {
                    File.Move(originalDataSourcePath, newDataSourcePath);
                }
                else
                {
                    Console.WriteLine($"Original data source not found: {originalDataSourcePath}");
                    return;
                }

                // Update the external link's DataSource property with the new absolute path
                externalLink.DataSource = newDataSourcePath;

                // Optionally, update Workbook.AbsolutePath if you want the workbook to think it resides
                // in the same folder as the new data source (not required for the link itself).
                wb.AbsolutePath = Path.GetDirectoryName(newDataSourcePath);

                // -----------------------------------------------------------------
                // 4. Save the modified workbook.
                // -----------------------------------------------------------------
                string modifiedWorkbookPath = Path.Combine(tempFolder, "WorkbookWithLink_Modified.xlsx");
                wb.Save(modifiedWorkbookPath, SaveFormat.Xlsx);

                // -----------------------------------------------------------------
                // 5. Verify the change by reloading the saved workbook.
                // -----------------------------------------------------------------
                if (!File.Exists(modifiedWorkbookPath))
                {
                    Console.WriteLine($"Modified workbook not found: {modifiedWorkbookPath}");
                    return;
                }

                Workbook verifyWb = new Workbook(modifiedWorkbookPath);
                ExternalLink verifyLink = verifyWb.Worksheets.ExternalLinks[0];
                Console.WriteLine("After modification:");
                Console.WriteLine($"  DataSource : {verifyLink.DataSource}");
                Console.WriteLine($"  Workbook saved to : {modifiedWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }

            // Clean up (optional)
            // Directory.Delete(tempFolder, true);
        }

        private static void CreateSampleDataSource(string filePath)
        {
            try
            {
                Workbook dataWb = new Workbook();
                Worksheet sheet = dataWb.Worksheets[0];
                sheet.Name = "Data";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue(100);
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue(200);

                dataWb.Save(filePath, SaveFormat.Xlsx);
                Console.WriteLine($"Created external data source at: {filePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create data source: {ex.Message}");
            }
        }

        private static void CreateWorkbookWithExternalLink(string workbookPath, string dataSourcePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "LinkSheet";

                // Add an external link that points to the data source file.
                wb.Worksheets.ExternalLinks.Add(dataSourcePath, new string[] { "Data!A1:B3" });

                // Add formulas that use the external link to demonstrate it works.
                string fileName = Path.GetFileName(dataSourcePath);
                ws.Cells["A1"].Formula = $"='[{fileName}]Data'!A1";
                ws.Cells["A2"].Formula = $"='[{fileName}]Data'!A2";

                // Save the workbook so that it has a physical location.
                wb.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Created workbook with external link at: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create workbook with external link: {ex.Message}");
            }
        }
    }
}
