// Title: Convert HTML with Nested Tables to Separate Excel Worksheets Using Aspose.Cells for .NET (C#)
// Common Searches: c# Aspose.Cells convert HTML file with nested tables to multiple worksheets | how to extract nested tables from an XHTML document and save each as a separate sheet using Aspose.Cells | recursive HTML table parsing in C# to generate separate Excel worksheets with Aspose.Cells | Aspose.Cells create a new worksheet for each level of nested tables in an HTML document | auto‑fit columns after converting HTML tables to Excel using Aspose.Cells in .NET | handle file‑not‑found error when loading HTML for Excel conversion with Aspose.Cells C#
// Tags: Aspose.Cells HTML to Excel with nested tables | C# recursive processing of HTML tables to worksheets | Create worksheet per table level Aspose.Cells | XDocument load well‑formed XHTML for Excel export | AutoFitColumns after HTML conversion Aspose.Cells | Error handling for missing HTML file in C# conversion

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using Aspose.Cells;

namespace HtmlToExcelNestedTables
{
    // The example loads a well‑formed XHTML file, finds top‑level <table> elements, and recursively processes each table and any nested tables. For every table it adds a new worksheet named with its nesting level and index, writes plain‑text cell values, auto‑fits columns, and continues deeper for nested tables. After all tables are processed, the workbook is saved as output.xlsx with comprehensive error handling for missing files, loading issues, and save failures.
    class Program
    {
        // Keeps track of how many tables we have processed at each nesting level
        private static readonly Dictionary<int, int> LevelCounters = new Dictionary<int, int>();

        static void Main(string[] args)
        {
            // Path to the input HTML file (first argument or default)
            string htmlPath = args.Length > 0 ? args[0] : "input.html";

            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                return;
            }

            XDocument htmlDoc;
            try
            {
                // Load the HTML document as XML (assumes well‑formed XHTML)
                htmlDoc = XDocument.Load(htmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading HTML file: {ex.Message}");
                return;
            }

            // Create a new workbook that will hold the worksheets for each table level
            var workbook = new Workbook();

            try
            {
                // Find all top‑level <table> elements (those that are not inside another table)
                var topTables = htmlDoc.Descendants("table")
                                       .Where(t => !t.Ancestors("table").Any())
                                       .ToList();

                if (topTables.Count == 0)
                {
                    Console.WriteLine("No tables found in the HTML document.");
                    return;
                }

                // Process each top‑level table as level 1
                int topIndex = 1;
                foreach (var tableElement in topTables)
                {
                    try
                    {
                        ProcessTable(tableElement, workbook, 1, topIndex);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing table #{topIndex}: {ex.Message}");
                    }
                    topIndex++;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing tables: {ex.Message}");
                return;
            }

            // Save the resulting workbook
            string outputPath = "output.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully saved Excel file to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving Excel file: {ex.Message}");
            }
        }

        /// <param name="tableElement">The XElement representing the &lt;table&gt;.</param>
        /// <param name="workbook">The Aspose.Cells Workbook to add worksheets to.</param>
        /// <param name="level">Current nesting level (1 = top level).</param>
        /// <param name="index">Sequential index of the table at this level (used for naming).</param>
        private static void ProcessTable(XElement tableElement, Workbook workbook, int level, int index)
        {
            try
            {
                // Ensure a counter exists for this level
                if (!LevelCounters.ContainsKey(level))
                    LevelCounters[level] = 0;
                LevelCounters[level]++;

                // Create a worksheet name that reflects the nesting level and order
                string sheetName = $"Level{level}_{index}";
                // Add the worksheet; the Add method returns a Worksheet in newer API versions
                Worksheet worksheet = workbook.Worksheets.Add(sheetName);
                Cells cells = worksheet.Cells;

                // Select rows: <tr> directly under <table> or inside <tbody>/<thead>/<tfoot>
                var rowNodes = tableElement.Elements()
                                           .Where(e => e.Name == "tr")
                                           .Concat(
                                               tableElement.Elements()
                                                          .Where(e => e.Name == "tbody" || e.Name == "thead" || e.Name == "tfoot")
                                                          .SelectMany(section => section.Elements("tr"))
                                           )
                                           .ToList();

                int rowIndex = 0;
                foreach (var rowElement in rowNodes)
                {
                    // Select cells: <td> and <th>
                    var cellElements = rowElement.Elements()
                                                 .Where(e => e.Name == "td" || e.Name == "th")
                                                 .ToList();

                    if (cellElements.Count == 0)
                        continue;

                    int colIndex = 0;
                    foreach (var cellElement in cellElements)
                    {
                        // Extract plain text (ignoring inner HTML tags)
                        string cellText = cellElement.Value.Trim();

                        // Write the text to the corresponding Excel cell
                        cells[rowIndex, colIndex].PutValue(cellText);

                        // Check for nested tables inside this cell
                        var nestedTables = cellElement.Descendants("table").ToList();
                        if (nestedTables.Count > 0)
                        {
                            int nestedIndex = 1;
                            foreach (var nestedTable in nestedTables)
                            {
                                // Recursively process each nested table as a deeper level
                                ProcessTable(nestedTable, workbook, level + 1, nestedIndex);
                                nestedIndex++;
                            }
                        }

                        colIndex++;
                    }

                    rowIndex++;
                }

                // Auto‑fit columns for better readability
                worksheet.AutoFitColumns();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing table at level {level}, index {index}: {ex.Message}");
            }
        }
    }
}
