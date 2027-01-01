// Title: Verify that an Excel workbook opens correctly after adding custom Ribbon XML and saving to a new path with Aspose.Cells for .NET
// Common Searches: how to test opening of an Excel file after embedding custom ribbon XML using Aspose.Cells C# | Aspose.Cells verify workbook loads after adding CustomXmlParts and changing file location | C# code to add custom UI XML to a workbook and ensure it can be opened without errors | check Excel workbook integrity after saving with custom ribbon in Aspose.Cells | load workbook with custom ribbon XML to validate no exceptions Aspose.Cells .NET
// Tags: custom ribbon xml injection Aspose.Cells | save workbook to alternate location C# | verify workbook load Aspose.Cells | custom UI part handling .NET | excel file validation after custom UI Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

// The example creates a temporary Excel workbook, populates sample data, injects custom Ribbon XML via the CustomXmlParts collection, saves the modified workbook to a different file path, and then reloads it to confirm the file opens without errors and the data can be read.
class Program
{
    static void Main()
    {
        // Create a temporary folder for the demo files
        string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsDemo");
        Directory.CreateDirectory(tempFolder);

        // Paths for the original and the modified workbook
        string originalPath = Path.Combine(tempFolder, "OriginalWorkbook.xlsx");
        string modifiedPath = Path.Combine(tempFolder, "WorkbookWithCustomRibbon.xlsx");

        try
        {
            // ------------------------------------------------------------
            // 1. Create a simple workbook and save it (original workbook)
            // ------------------------------------------------------------
            Workbook originalWorkbook = new Workbook();
            Worksheet sheet = originalWorkbook.Worksheets[0];
            sheet.Name = "Data";

            // Add a few sample cells so the file is not empty
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(2.5);
            sheet.Cells["A3"].PutValue("Orange");
            sheet.Cells["B3"].PutValue(1.8);
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Save the original workbook
            originalWorkbook.Save(originalPath, SaveFormat.Xlsx);
            Console.WriteLine($"Original workbook saved to: {originalPath}");

            // ------------------------------------------------------------
            // 2. Apply custom Ribbon XML (Custom UI) to the workbook
            // ------------------------------------------------------------
            // Sample custom UI XML that hides the Home tab – this is just for demo.
            string customUiXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab idMso=""TabHome"" visible=""false""/>
    </tabs>
  </ribbon>
</customUI>";

            // Add the custom XML part. Convert the XML string to a UTF‑8 byte array.
            // The second parameter (schemaData) can be null when no schema is required.
            byte[] xmlBytes = Encoding.UTF8.GetBytes(customUiXml);
            originalWorkbook.CustomXmlParts.Add(xmlBytes, null);
            Console.WriteLine("Custom Ribbon XML added to the workbook.");

            // ------------------------------------------------------------
            // 3. Save the workbook to a new location (path change)
            // ------------------------------------------------------------
            originalWorkbook.Save(modifiedPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook with custom ribbon saved to: {modifiedPath}");

            // ------------------------------------------------------------
            // 4. Verify that the workbook opens without errors after the changes
            // ------------------------------------------------------------
            if (!File.Exists(modifiedPath))
            {
                throw new FileNotFoundException("Modified workbook file not found.", modifiedPath);
            }

            try
            {
                Workbook verificationWorkbook = new Workbook(modifiedPath);
                // Access a cell to ensure the workbook is fully loaded
                string testValue = verificationWorkbook.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine("Verification succeeded: Workbook opened and read successfully.");
                Console.WriteLine($"Sample cell A1 value: {testValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Verification failed: Unable to open the modified workbook.");
                Console.WriteLine($"Error details: {ex.Message}");
                Environment.Exit(1);
            }
        }
        catch (Exception e)
        {
            Console.WriteLine("An unexpected error occurred during the demo:");
            Console.WriteLine(e.ToString());
            Environment.Exit(1);
        }
        finally
        {
            // Optional: clean up temporary files (comment out if you want to inspect the files)
            // File.Delete(originalPath);
            // File.Delete(modifiedPath);
            // Directory.Delete(tempFolder, true);
        }

        // Indicate successful completion
        Console.WriteLine("Demo completed without errors.");
    }
}
