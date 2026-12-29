using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace CustomRibbonLibrary
{
    /// <summary>
    /// Provides helper methods to embed a custom Ribbon XML into an Excel workbook
    /// and to update external link paths.
    /// </summary>
    public static class RibbonHelper
    {
        /// <summary>
        /// Embeds the supplied Ribbon XML into the workbook as a custom XML part.
        /// The XML is added with the namespace required for Office custom UI.
        /// </summary>
        /// <param name="workbook">The workbook to modify.</param>
        /// <param name="ribbonXml">The raw Ribbon XML string.</param>
        public static void AddCustomRibbon(Workbook workbook, string ribbonXml)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrWhiteSpace(ribbonXml)) throw new ArgumentException("Ribbon XML cannot be null or empty.", nameof(ribbonXml));

            const string customUiId = "http://schemas.microsoft.com/office/2006/01/customui";

            // Remove any existing custom UI part with the same ID
            for (int i = workbook.CustomXmlParts.Count - 1; i >= 0; i--)
            {
                var part = workbook.CustomXmlParts[i];
                if (!string.IsNullOrEmpty(part.ID) && part.ID.Equals(customUiId, StringComparison.OrdinalIgnoreCase))
                {
                    workbook.CustomXmlParts.RemoveAt(i);
                }
            }

            // Add the new custom UI part (data only, schema is optional)
            int index = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(ribbonXml), null);
            var newPart = workbook.CustomXmlParts[index];
            newPart.ID = customUiId; // Identify this part as the ribbon part
        }

        /// <summary>
        /// Updates all external link paths in the workbook that start with <paramref name="oldRoot"/>
        /// to start with <paramref name="newRoot"/>.
        /// </summary>
        /// <param name="workbook">The workbook whose external links will be examined.</param>
        /// <param name="oldRoot">The old root folder (e.g., "C:\\OldFolder\\").</param>
        /// <param name="newRoot">The new root folder (e.g., "D:\\NewFolder\\").</param>
        public static void UpdateExternalLinkPaths(Workbook workbook, string oldRoot, string newRoot)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrEmpty(oldRoot)) throw new ArgumentException("Old root cannot be null or empty.", nameof(oldRoot));
            if (string.IsNullOrEmpty(newRoot)) throw new ArgumentException("New root cannot be null or empty.", nameof(newRoot));

            try
            {
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    var externalLinksProp = sheet.GetType().GetProperty("ExternalLinks");
                    if (externalLinksProp == null) continue; // Property not available in this version

                    var externalLinks = externalLinksProp.GetValue(sheet) as System.Collections.IEnumerable;
                    if (externalLinks == null) continue;

                    foreach (var linkObj in externalLinks)
                    {
                        var linkType = linkObj.GetType();
                        var pathProp = linkType.GetProperty("Path");
                        if (pathProp == null || !pathProp.CanRead || !pathProp.CanWrite) continue;

                        string currentPath = pathProp.GetValue(linkObj) as string;
                        if (!string.IsNullOrEmpty(currentPath) &&
                            currentPath.StartsWith(oldRoot, StringComparison.OrdinalIgnoreCase))
                        {
                            string relativePart = currentPath.Substring(oldRoot.Length);
                            string updatedPath = Path.Combine(newRoot, relativePart);
                            pathProp.SetValue(linkObj, updatedPath);
                            Console.WriteLine($"Updated external link in sheet \"{sheet.Name}\" from \"{currentPath}\" to \"{updatedPath}\".");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("External link update failed: " + ex.Message);
            }
        }
    }

    class Program
    {
        /// <summary>
        /// Demonstrates packaging of custom ribbon XML and path update logic using the reusable library.
        /// </summary>
        static void Main(string[] args)
        {
            // Expected files in the executable directory:
            //   input.xlsx   – the workbook to modify (must exist)
            //   ribbon.xml   – the custom Ribbon XML definition (must exist)
            const string inputWorkbookPath = "input.xlsx";
            const string ribbonXmlPath = "ribbon.xml";
            const string outputWorkbookPath = "output_with_ribbon.xlsx";

            // Define old and new root folders for external link path updates.
            // Adjust these values to match your environment.
            const string oldRootFolder = @"C:\OldData\";
            const string newRootFolder = @"D:\NewData\";

            try
            {
                // Load the workbook
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.Error.WriteLine($"Error: Input workbook \"{inputWorkbookPath}\" not found.");
                    return;
                }

                Workbook workbook = new Workbook(inputWorkbookPath);
                Console.WriteLine($"Loaded workbook \"{inputWorkbookPath}\" successfully.");

                // Read Ribbon XML
                if (!File.Exists(ribbonXmlPath))
                {
                    Console.Error.WriteLine($"Error: Ribbon XML file \"{ribbonXmlPath}\" not found.");
                    return;
                }

                string ribbonXml = File.ReadAllText(ribbonXmlPath);
                Console.WriteLine($"Read Ribbon XML from \"{ribbonXmlPath}\" (length: {ribbonXml.Length} characters).");

                // Add the custom Ribbon to the workbook
                RibbonHelper.AddCustomRibbon(workbook, ribbonXml);
                Console.WriteLine("Custom Ribbon XML embedded into the workbook.");

                // Update external link paths
                RibbonHelper.UpdateExternalLinkPaths(workbook, oldRootFolder, newRootFolder);
                Console.WriteLine("External link paths update completed.");

                // Save the modified workbook
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved as \"{outputWorkbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}