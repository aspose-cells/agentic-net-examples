// Title: How to update an Excel custom ribbon XML namespace to the latest Office version and embed it into a workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# replace old customUI namespace with http://schemas.microsoft.com/office/2009/07/customui in ribbon XML | embed updated ribbon XML as a custom XML part in an Excel workbook with Aspose.Cells | remove existing custom UI parts and add new ribbon definition programmatically using Aspose.Cells | command line tool to refresh ribbon XML namespace in Excel files via Aspose.Cells .NET | update Excel custom ribbon to Office 2009 namespace using C# and Aspose.Cells
// Tags: customUI namespace upgrade Aspose.Cells | embed ribbon XML custom part C# | remove existing custom UI parts Aspose.Cells | update ribbon XML Office 2009 namespace | Excel workbook custom ribbon manipulation Aspose.Cells

using System;
using System.IO;
using System.Text;
using System.Xml.Linq;
using Aspose.Cells;

namespace RibbonXmlUpdater
{
    // The sample loads an Excel workbook with Aspose.Cells, reads a custom ribbon XML file, replaces its root namespace with the latest Office custom UI namespace (http://schemas.microsoft.com/office/2009/07/customui), removes any existing custom UI parts from the workbook, adds the revised ribbon XML as a new custom XML part, and saves the workbook to the specified output location.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RibbonXmlUpdater <WorkbookPath> <RibbonXmlPath> [<OutputWorkbookPath>]");
                return;
            }

            string workbookPath = args[0];
            string ribbonXmlPath = args[1];
            string outputWorkbookPath = args.Length >= 3 ? args[2] : workbookPath;

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(ribbonXmlPath))
            {
                Console.WriteLine($"Error: Ribbon XML file not found at '{ribbonXmlPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Load the original ribbon XML
                XDocument ribbonDoc = XDocument.Load(ribbonXmlPath);

                // Ensure the document has a root element
                if (ribbonDoc.Root == null)
                {
                    Console.WriteLine("Error: Ribbon XML does not contain a root element.");
                    return;
                }

                // Determine the latest Office custom UI namespace.
                XNamespace oldNs = ribbonDoc.Root.GetDefaultNamespace();
                XNamespace latestNs = "http://schemas.microsoft.com/office/2009/07/customui";

                if (!oldNs.Equals(latestNs))
                {
                    // Replace the namespace on the root element and all descendants.
                    ReplaceNamespace(ribbonDoc.Root, oldNs, latestNs);
                    Console.WriteLine($"Updated ribbon XML namespace from '{oldNs}' to '{latestNs}'.");
                }
                else
                {
                    Console.WriteLine("Ribbon XML already uses the latest namespace.");
                }

                // Serialize the updated XML to a string
                string updatedRibbonXml;
                using (var ms = new MemoryStream())
                {
                    ribbonDoc.Save(ms);
                    ms.Position = 0;
                    using (var sr = new StreamReader(ms, Encoding.UTF8))
                    {
                        updatedRibbonXml = sr.ReadToEnd();
                    }
                }

                // Remove any existing custom UI parts that contain ribbon XML
                var customXmlParts = workbook.CustomXmlParts;
                for (int i = customXmlParts.Count - 1; i >= 0; i--)
                {
                    var part = customXmlParts[i];
                    if (part.Data != null)
                    {
                        string partContent = Encoding.UTF8.GetString(part.Data);
                        if (partContent.Contains("<customUI"))
                        {
                            customXmlParts.RemoveAt(i);
                            Console.WriteLine($"Removed existing custom UI part at index {i}.");
                        }
                    }
                }

                // Add the updated ribbon XML as a new custom XML part.
                // The Add method requires the XML data as a byte array and an optional schema (null here).
                byte[] ribbonBytes = Encoding.UTF8.GetBytes(updatedRibbonXml);
                int newPartIndex = customXmlParts.Add(ribbonBytes, null);
                Console.WriteLine($"Added updated ribbon XML as custom XML part at index {newPartIndex}.");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputWorkbookPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved successfully to '{outputWorkbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void ReplaceNamespace(XElement element, XNamespace oldNs, XNamespace newNs)
        {
            // Change the element's name to use the new namespace
            element.Name = newNs + element.Name.LocalName;

            // Update attributes that are in the old namespace
            foreach (var attr in element.Attributes())
            {
                if (attr.IsNamespaceDeclaration)
                    continue; // Skip xmlns declarations

                if (attr.Name.Namespace == oldNs)
                {
                    XName newName = newNs + attr.Name.LocalName;
                    string value = attr.Value;
                    attr.Remove();
                    element.SetAttributeValue(newName, value);
                }
            }

            // Recurse into child elements
            foreach (var child in element.Elements())
            {
                ReplaceNamespace(child, oldNs, newNs);
            }
        }
    }
}
