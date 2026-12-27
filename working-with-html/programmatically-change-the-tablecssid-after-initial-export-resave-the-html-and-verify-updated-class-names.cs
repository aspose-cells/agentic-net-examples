using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Saving;

namespace AsposeCellsTableCssIdDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and add a simple table (ListObject)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some data (A1:C4)
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Score");

                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Alice");
                cells["C2"].PutValue(85);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Bob");
                cells["C3"].PutValue(92);

                cells["A4"].PutValue(3);
                cells["B4"].PutValue("Charlie");
                cells["C4"].PutValue(78);

                // Create a ListObject (Excel Table) covering A1:C4
                // Add returns the index of the newly created table
                int tableIndex = sheet.ListObjects.Add(0, 0, 4, 3, true);
                ListObject table = sheet.ListObjects[tableIndex];
                // Use DisplayName to set the table name (used as HTML id)
                table.DisplayName = "DemoTable";

                // -----------------------------------------------------------------
                // 2. Export to HTML (first export) using the initial table name as ID
                // -----------------------------------------------------------------
                string initialId = table.DisplayName; // "DemoTable"
                string htmlFile1 = "ExportInitial.html";

                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                workbook.Save(htmlFile1, htmlOptions);
                Console.WriteLine($"Initial HTML saved to '{htmlFile1}' with Table ID = '{initialId}'.");

                // -----------------------------------------------------------------
                // 3. Change the Table name (which becomes the HTML id), re‑export
                // -----------------------------------------------------------------
                string updatedId = "UpdatedDemoTable";
                table.DisplayName = updatedId;

                string htmlFile2 = "ExportUpdated.html";
                workbook.Save(htmlFile2, htmlOptions);
                Console.WriteLine($"Updated HTML saved to '{htmlFile2}' with Table ID = '{updatedId}'.");

                // -----------------------------------------------------------------
                // 4. Verify that the HTML files contain the expected ID attributes
                // -----------------------------------------------------------------
                VerifyIdInHtml(htmlFile1, initialId);
                VerifyIdInHtml(htmlFile2, updatedId);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Reads the generated HTML file and checks whether the supplied identifier
        /// appears as an id attribute of the exported table.
        /// </summary>
        /// <param name="htmlPath">Path to the HTML file.</param>
        /// <param name="expectedId">The id that should be present.</param>
        private static void VerifyIdInHtml(string htmlPath, string expectedId)
        {
            try
            {
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Verification failed: file '{htmlPath}' does not exist.");
                    return;
                }

                string htmlContent = File.ReadAllText(htmlPath);

                // Look for <table id="expectedId">
                bool contains = htmlContent.Contains($"id=\"{expectedId}\"") ||
                                htmlContent.Contains($"id=\"{expectedId} ");

                if (contains)
                {
                    Console.WriteLine($"Verification succeeded: '{expectedId}' found in '{Path.GetFileName(htmlPath)}'.");
                }
                else
                {
                    Console.WriteLine($"Verification failed: '{expectedId}' NOT found in '{Path.GetFileName(htmlPath)}'.");
                    // Optional snippet for debugging
                    int idx = htmlContent.IndexOf("<table", StringComparison.OrdinalIgnoreCase);
                    if (idx >= 0)
                    {
                        int endIdx = htmlContent.IndexOf('>', idx);
                        if (endIdx > idx)
                        {
                            Console.WriteLine("Snippet of the <table> tag:");
                            Console.WriteLine(htmlContent.Substring(idx, endIdx - idx + 1));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during verification of '{htmlPath}': {ex.Message}");
            }
        }
    }
}