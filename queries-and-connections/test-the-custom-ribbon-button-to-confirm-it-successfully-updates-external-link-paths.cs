// Title: Update external workbook link paths after moving the source file with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# update external link DataSource after moving source file | programmatically change external link path in Excel workbook using Aspose.Cells | simulate custom ribbon button to refresh external links in .NET | move Excel file and update linked workbook reference with Aspose.Cells API | display external link information before and after path change in C#
// Tags: Aspose.Cells external link DataSource update | C# move source workbook and adjust link path | Aspose.Cells ExternalLinks collection modification | custom ribbon button simulation Aspose.Cells | display external link details Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkPathUpdater
{
    // The example creates a source workbook and a target workbook that references it via an external link, shows the link details, then simulates a custom ribbon button by moving the source file to a new folder and updating the target workbook's ExternalLink.DataSource to the new location, finally saving and displaying the updated link information.
    class Program
    {
        // Paths used in the demo
        private static readonly string BaseDirectory = Path.Combine(Directory.GetCurrentDirectory(), "DemoData");
        private static readonly string OriginalFolder = Path.Combine(BaseDirectory, "Original");
        private static readonly string NewFolder = Path.Combine(BaseDirectory, "Moved");
        private static readonly string SourceFileName = "SourceWorkbook.xlsx";
        private static readonly string TargetFileName = "TargetWorkbook.xlsx";

        static void Main(string[] args)
        {
            try
            {
                PrepareDemoFolders();
                CreateSourceWorkbook();
                CreateTargetWorkbookWithExternalLink();

                Console.WriteLine("=== BEFORE UPDATE ===");
                DisplayExternalLinkInfo(TargetFileName);

                // Simulate the custom ribbon button action: move source file and update link path
                SimulateRibbonButtonAction();

                Console.WriteLine("\n=== AFTER UPDATE ===");
                DisplayExternalLinkInfo(TargetFileName);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void PrepareDemoFolders()
        {
            // Clean previous runs
            if (Directory.Exists(BaseDirectory))
                Directory.Delete(BaseDirectory, true);

            Directory.CreateDirectory(OriginalFolder);
            Directory.CreateDirectory(NewFolder);
        }

        private static void CreateSourceWorkbook()
        {
            try
            {
                Workbook source = new Workbook();
                Worksheet sheet = source.Worksheets[0];
                sheet.Name = "Data";

                // Populate some data
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue(100);
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue(200);

                string sourcePath = Path.Combine(OriginalFolder, SourceFileName);
                source.Save(sourcePath);
                Console.WriteLine($"Source workbook created at: {sourcePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating source workbook: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Creates a workbook that contains an external link to the source workbook.
        /// </summary>
        private static void CreateTargetWorkbookWithExternalLink()
        {
            try
            {
                Workbook target = new Workbook();
                Worksheet sheet = target.Worksheets[0];
                sheet.Name = "Summary";

                // Add a formula that references the external workbook
                // Use the external link syntax: =[ExternalFile.xlsx]SheetName!Cell
                sheet.Cells["A1"].Formula = $"=[{SourceFileName}]Data!B2";

                // Register the external link explicitly (required for UpdateLinkedDataSource)
                string externalPath = Path.Combine(OriginalFolder, SourceFileName);
                target.Worksheets.ExternalLinks.Add(externalPath, new string[] { "Data!B2" });

                string targetPath = Path.Combine(BaseDirectory, TargetFileName);
                target.Save(targetPath);
                Console.WriteLine($"Target workbook with external link created at: {targetPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating target workbook: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Displays the DataSource of each external link in the specified workbook.
        /// </summary>
        private static void DisplayExternalLinkInfo(string workbookFileName)
        {
            string workbookPath = Path.Combine(BaseDirectory, workbookFileName);
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Workbook not found: {workbookPath}");
                return;
            }

            try
            {
                Workbook wb = new Workbook(workbookPath);
                ExternalLinkCollection links = wb.Worksheets.ExternalLinks;

                if (links.Count == 0)
                {
                    Console.WriteLine("No external links found.");
                    return;
                }

                for (int i = 0; i < links.Count; i++)
                {
                    ExternalLink link = links[i];
                    Console.WriteLine($"Link #{i + 1}");
                    Console.WriteLine($"  DataSource : {link.DataSource}");
                    // Referred areas are not available in all versions; display placeholder if not supported
                    try
                    {
                        // Some versions expose ReferredAreas; if not, this will throw
                        var areas = link.GetType().GetProperty("ReferredAreas")?.GetValue(link) as string[];
                        if (areas != null && areas.Length > 0)
                            Console.WriteLine($"  Referenced Areas : {string.Join(", ", areas)}");
                        else
                            Console.WriteLine("  Referenced Areas : (none)");
                    }
                    catch
                    {
                        Console.WriteLine("  Referenced Areas : (unsupported in this version)");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading workbook '{workbookPath}': {ex.Message}");
            }
        }

        /// <summary>
        /// Simulates the custom ribbon button logic:
        /// 1. Moves the source workbook to a new folder.
        /// 2. Updates the external link path in the target workbook to point to the new location.
        /// 3. Saves the target workbook.
        /// </summary>
        private static void SimulateRibbonButtonAction()
        {
            try
            {
                // 1. Move the source workbook
                string oldSourcePath = Path.Combine(OriginalFolder, SourceFileName);
                string newSourcePath = Path.Combine(NewFolder, SourceFileName);

                if (!File.Exists(oldSourcePath))
                    throw new FileNotFoundException("Original source workbook not found.", oldSourcePath);

                // Ensure destination directory exists
                if (!Directory.Exists(NewFolder))
                    Directory.CreateDirectory(NewFolder);

                File.Move(oldSourcePath, newSourcePath);
                Console.WriteLine($"Source workbook moved to: {newSourcePath}");

                // 2. Load the target workbook and update its external link
                string targetPath = Path.Combine(BaseDirectory, TargetFileName);
                if (!File.Exists(targetPath))
                    throw new FileNotFoundException("Target workbook not found.", targetPath);

                Workbook targetWb = new Workbook(targetPath);
                ExternalLinkCollection externalLinks = targetWb.Worksheets.ExternalLinks;

                if (externalLinks.Count == 0)
                    throw new InvalidOperationException("Target workbook does not contain any external links to update.");

                // Update each link's DataSource to the new location
                for (int i = 0; i < externalLinks.Count; i++)
                {
                    ExternalLink link = externalLinks[i];
                    Console.WriteLine($"Updating link #{i + 1} from '{link.DataSource}' to '{newSourcePath}'");
                    link.DataSource = newSourcePath;
                }

                // 3. Save the updated target workbook (overwrite)
                targetWb.Save(targetPath);
                Console.WriteLine($"Target workbook saved after link update: {targetPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during ribbon button simulation: {ex.Message}");
                throw;
            }
        }
    }
}
