using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        // Path for the generated HTML file
        const string htmlFilePath = "ExportHiddenRowsColumns.html";

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // -------------------------------------------------
        // 1. Populate data for two tables
        // -------------------------------------------------
        // Visible table data (A1:C3)
        sheet.Cells["A1"].PutValue("ID");
        sheet.Cells["B1"].PutValue("Name");
        sheet.Cells["C1"].PutValue("Score");
        sheet.Cells["A2"].PutValue(1);
        sheet.Cells["B2"].PutValue("Alice");
        sheet.Cells["C2"].PutValue(85);
        sheet.Cells["A3"].PutValue(2);
        sheet.Cells["B3"].PutValue("Bob");
        sheet.Cells["C3"].PutValue(92);

        // Hidden table data (A5:C7) – rows will be hidden later
        sheet.Cells["A5"].PutValue("ID");
        sheet.Cells["B5"].PutValue("Name");
        sheet.Cells["C5"].PutValue("Score");
        sheet.Cells["A6"].PutValue(3);
        sheet.Cells["B6"].PutValue("Charlie");
        sheet.Cells["C6"].PutValue(78);
        sheet.Cells["A7"].PutValue(4);
        sheet.Cells["B7"].PutValue("Diana");
        sheet.Cells["C7"].PutValue(88);

        // -------------------------------------------------
        // 2. Create ListObjects (tables) for both ranges
        // -------------------------------------------------
        // Visible table (has headers)
        int visibleIdx = sheet.ListObjects.Add(0, 0, 2, 2, true);
        ListObject visibleTable = sheet.ListObjects[visibleIdx];
        // Hidden table (has headers)
        int hiddenIdx = sheet.ListObjects.Add(4, 0, 2, 2, true);
        ListObject hiddenTable = sheet.ListObjects[hiddenIdx];

        // -------------------------------------------------
        // 3. Hide rows and columns that affect the hidden table
        // -------------------------------------------------
        // Hide rows 5‑7 (zero‑based indices 4‑6)
        for (int row = 4; row <= 6; row++)
        {
            sheet.Cells.HideRow(row);
        }

        // Additionally hide column C (index 2) to demonstrate column hiding
        sheet.Cells.HideColumn(2);

        // -------------------------------------------------
        // 4. Configure HTML export options
        // -------------------------------------------------
        HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.Html)
        {
            // Export only visible worksheets (default behavior)
            ExportHiddenWorksheet = false
        };

        // -------------------------------------------------
        // 5. Save the workbook as HTML
        // -------------------------------------------------
        try
        {
            workbook.Save(htmlFilePath, saveOptions);
            Console.WriteLine($"Workbook exported to HTML: {htmlFilePath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during HTML export: {ex.Message}");
            return;
        }

        // -------------------------------------------------
        // 6. Verify that TableCssId prefixes appear only on visible tables
        // -------------------------------------------------
        try
        {
            if (!File.Exists(htmlFilePath))
            {
                Console.WriteLine($"Verification failed: HTML file '{htmlFilePath}' not found.");
                return;
            }

            string htmlContent = File.ReadAllText(htmlFilePath);

            // Count occurrences of the default table CSS ID prefix (Aspose uses "tbl_" by default)
            int prefixCount = Regex.Matches(htmlContent, @"id\s*=\s*""tbl_").Count;

            // List the matched IDs for debugging
            var matches = Regex.Matches(htmlContent, @"id\s*=\s*""(tbl_[^""]+)""");
            Console.WriteLine("\nFound Table IDs with the specified prefix:");
            foreach (Match m in matches)
            {
                Console.WriteLine($"  {m.Groups[1].Value}");
            }

            // Expected: only one visible table should generate an ID with the prefix
            if (prefixCount == 1)
            {
                Console.WriteLine("\nSUCCESS: TableCssId prefix appears only on the visible table.");
            }
            else
            {
                Console.WriteLine($"\nFAILURE: Expected 1 table with prefix, but found {prefixCount}.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during verification: {ex.Message}");
        }
    }
}