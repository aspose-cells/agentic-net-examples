using System;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace CustomXmlAndFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "CustomXmlFreezeDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // ------------------------------------------------------------
                // 1. Add custom XML parts to the workbook
                // ------------------------------------------------------------
                // Sample XML data for two parts
                string xmlData1 = "<Root><Item>First Part</Item></Root>";
                string xmlData2 = "<Root><Item>Second Part</Item></Root>";

                // Convert XML strings to UTF‑8 byte arrays
                byte[] dataBytes1 = Encoding.UTF8.GetBytes(xmlData1);
                byte[] dataBytes2 = Encoding.UTF8.GetBytes(xmlData2);

                // Add the parts (schema is optional, pass null)
                int partIndex1 = workbook.CustomXmlParts.Add(dataBytes1, null);
                int partIndex2 = workbook.CustomXmlParts.Add(dataBytes2, null);

                // Retrieve the parts to obtain their IDs
                CustomXmlPart part1 = workbook.CustomXmlParts[partIndex1];
                CustomXmlPart part2 = workbook.CustomXmlParts[partIndex2];

                // Assign meaningful IDs (GUIDs) if you wish; otherwise keep the generated ones
                part1.ID = Guid.NewGuid().ToString();
                part2.ID = Guid.NewGuid().ToString();

                Console.WriteLine($"Added Custom XML Part 1 with ID: {part1.ID}");
                Console.WriteLine($"Added Custom XML Part 2 with ID: {part2.ID}");

                // ------------------------------------------------------------
                // 2. Write references (the IDs) into worksheet rows
                // ------------------------------------------------------------
                // Header
                sheet.Cells["A1"].PutValue("Custom XML Part ID");
                sheet.Cells["B1"].PutValue("Description");

                // Row 2 – reference to part 1
                sheet.Cells["A2"].PutValue(part1.ID);
                sheet.Cells["B2"].PutValue("First custom XML part");

                // Row 3 – reference to part 2
                sheet.Cells["A3"].PutValue(part2.ID);
                sheet.Cells["B3"].PutValue("Second custom XML part");

                // Add a few more rows that do NOT reference custom XML parts
                sheet.Cells["A4"].PutValue("Regular data");
                sheet.Cells["B4"].PutValue("Just a normal row");

                // ------------------------------------------------------------
                // 3. Determine the last row that contains a reference to a custom XML part
                // ------------------------------------------------------------
                var customIds = new System.Collections.Generic.HashSet<string>
                {
                    part1.ID,
                    part2.ID
                };

                int lastReferenceRow = -1; // zero‑based index; -1 means none found
                int firstDataRow = 1; // zero‑based (row 2 in Excel)
                int maxRowsToCheck = sheet.Cells.MaxDataRow; // last used row

                for (int row = firstDataRow; row <= maxRowsToCheck; row++)
                {
                    string cellValue = sheet.Cells[row, 0].StringValue?.Trim();
                    if (!string.IsNullOrEmpty(cellValue) && customIds.Contains(cellValue))
                    {
                        lastReferenceRow = row;
                    }
                }

                // ------------------------------------------------------------
                // 4. Freeze rows up to (and including) the last reference row
                // ------------------------------------------------------------
                if (lastReferenceRow >= 0)
                {
                    // Freeze panes just below the last reference row.
                    // FreezePanes(row, column, freezedRows, freezedColumns)
                    int freezeRow = lastReferenceRow + 1; // split occurs after this row
                    sheet.FreezePanes(freezeRow, 0, freezeRow, 0);
                    Console.WriteLine($"Frozen rows 1 through {freezeRow} for easy navigation.");
                }
                else
                {
                    Console.WriteLine("No rows referencing custom XML parts were found; no freeze applied.");
                }

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}