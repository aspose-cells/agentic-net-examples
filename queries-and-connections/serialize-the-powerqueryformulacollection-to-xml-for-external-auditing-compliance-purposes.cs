// Title: Export Power Query formulas from an Excel workbook to XML with Aspose.Cells for .NET (C#)
// Common Searches: how to export Power Query formulas from an Excel file to XML using Aspose.Cells in C# | Aspose.Cells .NET code to serialize PowerQueryFormulaCollection to an XML document | C# example for extracting Power Query definitions from a workbook and saving as XML | generate XML audit file of Power Query formulas in Excel with Aspose.Cells | save PowerQueryFormulaCollection to XML for compliance reporting in .NET | convert Excel DataMashup Power Query formulas to XML with Aspose.Cells library
// Tags: Aspose.Cells PowerQueryFormulaCollection export to XML | C# extract Power Query definitions from Excel workbook | DataMashup Power Query formula serialization .NET | audit compliance XML generation from Excel data mashup | PowerQueryFormulaItem XML mapping using Aspose.Cells | serialize Power Query collection with Aspose.Cells C#

using System;
using System.IO;
using System.Xml.Linq;
using Aspose.Cells;
using Aspose.Cells.QueryTables;

namespace AsposeCellsPowerQueryXmlExport
{
    // The C# program loads an Excel workbook via Aspose.Cells, accesses its DataMashup PowerQueryFormulas collection, iterates through each PowerQueryFormula and any associated PowerQueryFormulaItems, builds a structured XML document containing all formula properties and item details, and writes the XML to a user‑specified path while handling file validation and directory creation errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output XML path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: AsposeCellsPowerQueryXmlExport <inputWorkbookPath> <outputXmlPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1]; // corrected index

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputPath}'.");
                return;
            }

            // Ensure output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine($"Error creating output directory: {dirEx.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the Power Query formulas collection
                PowerQueryFormulaCollection formulas = workbook.DataMashup?.PowerQueryFormulas;

                // Create the root XML element
                XElement root = new XElement("PowerQueryFormulas");

                if (formulas != null && formulas.Count > 0)
                {
                    foreach (PowerQueryFormula formula in formulas)
                    {
                        if (formula == null) continue;

                        XElement formulaElement = new XElement("PowerQueryFormula",
                            new XElement("Name", formula.Name ?? string.Empty),
                            new XElement("Description", formula.Description ?? string.Empty),
                            new XElement("GroupName", formula.GroupName ?? string.Empty),
                            new XElement("Type", formula.Type.ToString()),
                            new XElement("FormulaDefinition", formula.FormulaDefinition ?? string.Empty)
                        );

                        // Serialize items if any
                        var items = formula.PowerQueryFormulaItems;
                        if (items != null && items.Count > 0)
                        {
                            XElement itemsElement = new XElement("Items");
                            foreach (PowerQueryFormulaItem item in items)
                            {
                                if (item == null) continue;

                                XElement itemElement = new XElement("Item",
                                    new XElement("Name", item.Name ?? string.Empty),
                                    new XElement("ItemType", item.ItemType.ToString()),
                                    new XElement("TextValue", item.TextValue ?? string.Empty),
                                    new XElement("Value", item.Value?.ToString() ?? string.Empty)
                                );
                                itemsElement.Add(itemElement);
                            }
                            formulaElement.Add(itemsElement);
                        }

                        root.Add(formulaElement);
                    }
                }
                else
                {
                    Console.WriteLine("No Power Query formulas found in the workbook.");
                }

                // Build the XDocument and save
                XDocument doc = new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
                doc.Save(outputPath);

                Console.WriteLine($"Power Query formulas successfully serialized to XML at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
