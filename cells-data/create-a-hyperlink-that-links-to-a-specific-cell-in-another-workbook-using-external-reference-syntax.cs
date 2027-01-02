using System;
using System.IO;
using Aspose.Cells;

namespace HyperlinkExternalReferenceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the two workbooks
                string sourcePath = Path.Combine(Environment.CurrentDirectory, "SourceWorkbook.xlsx");
                string targetPath = Path.Combine(Environment.CurrentDirectory, "TargetWorkbook.xlsx");

                // Ensure the current directory exists
                if (!Directory.Exists(Environment.CurrentDirectory))
                {
                    Directory.CreateDirectory(Environment.CurrentDirectory);
                }

                // -------------------------------------------------
                // Step 1: Create the target workbook (the one we will link to)
                // -------------------------------------------------
                using (Workbook targetWorkbook = new Workbook())
                {
                    Worksheet targetSheet = targetWorkbook.Worksheets[0];
                    targetSheet.Name = "Sheet1";

                    // Put some data in the cell we will link to (B2)
                    targetSheet.Cells["B2"].PutValue("Linked Cell Content");

                    // Save the target workbook
                    targetWorkbook.Save(targetPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Target workbook saved to: {targetPath}");
                }

                // -------------------------------------------------
                // Step 2: Create the source workbook (the one that will contain the hyperlink)
                // -------------------------------------------------
                using (Workbook sourceWorkbook = new Workbook())
                {
                    Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                    sourceSheet.Name = "Sheet1";

                    // Add a visible label in A1 so we can see where the hyperlink is placed
                    sourceSheet.Cells["A1"].PutValue("Click here to go to TargetWorkbook.xlsx!B2");

                    // -------------------------------------------------
                    // Step 3: Add a hyperlink that points to a specific cell in the target workbook
                    // -------------------------------------------------
                    // External reference syntax used by Excel:
                    //   '[TargetWorkbook.xlsx]Sheet1'!B2
                    // For a hyperlink, we use a file link with a fragment that Excel understands.
                    // The format "TargetWorkbook.xlsx#Sheet1!B2" works for most Excel versions.
                    string externalReference = $"'{Path.GetFileName(targetPath)}'!B2";
                    string hyperlinkAddress = $"{Path.GetFileName(targetPath)}#Sheet1!B2";

                    // Add the hyperlink to cell A1 (firstRow = 0, firstColumn = 0, totalRows = 1, totalColumns = 1)
                    sourceSheet.Hyperlinks.Add(0, 0, 1, 1, hyperlinkAddress);

                    // Save the source workbook
                    sourceWorkbook.Save(sourcePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Source workbook with hyperlink saved to: {sourcePath}");

                    // -------------------------------------------------
                    // Step 4: Verify the hyperlink was added (optional console output)
                    // -------------------------------------------------
                    Hyperlink addedLink = sourceSheet.Hyperlinks[0];
                    Console.WriteLine("Hyperlink details:");
                    Console.WriteLine($"  Address : {addedLink.Address}");
                    Console.WriteLine($"  Text displayed (cell A1) : {sourceSheet.Cells["A1"].StringValue}");
                    Console.WriteLine($"  External reference syntax used : {externalReference}");
                }

                Console.WriteLine("Demo completed. Open the source workbook in Excel and click the hyperlink to navigate to the target cell.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}