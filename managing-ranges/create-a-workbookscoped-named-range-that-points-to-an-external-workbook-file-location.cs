// Title: Add a workbook‑scoped named range that references an external Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create workbook scoped named range pointing to another workbook | How to set RefersTo for an external workbook reference in Aspose.Cells | Define Excel external reference syntax for named range using Aspose.Cells .NET | C# code example for adding a named range that links to an external .xlsx file with Aspose.Cells | Create external data range in a main workbook using Aspose.Cells for .NET
// Tags: workbook scoped named range Aspose.Cells | external workbook reference C# | add named range RefersTo property Aspose.Cells | Excel external reference syntax .NET | create external data range .xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample creates an external workbook (ExternalData.xlsx) with sample data, then builds a main workbook and defines an Excel‑style external reference string (='[ExternalData.xlsx]Sheet1'!$A$1:$B$10). It adds a workbook‑scoped named range named "ExternalDataRange" using the RefersTo property, and saves both the external and main workbooks.
class Program
{
    static void Main()
    {
        // Paths for the external workbook and the workbook that will contain the named range
        string externalWorkbookPath = Path.Combine(Environment.CurrentDirectory, "ExternalData.xlsx");
        string mainWorkbookPath = Path.Combine(Environment.CurrentDirectory, "MainWorkbookWithExternalNamedRange.xlsx");

        try
        {
            // ------------------------------------------------------------
            // Step 1: Create an external workbook (the target of the reference)
            // ------------------------------------------------------------
            Workbook externalWb = new Workbook();
            Worksheet extSheet = externalWb.Worksheets[0];
            extSheet.Name = "Sheet1";

            // Populate some sample data in the external workbook
            extSheet.Cells["A1"].PutValue("ID");
            extSheet.Cells["B1"].PutValue("Value");
            for (int i = 2; i <= 11; i++)
            {
                extSheet.Cells[$"A{i}"].PutValue(i - 1);
                extSheet.Cells[$"B{i}"].PutValue((i - 1) * 10);
            }

            // Ensure the directory exists before saving
            string externalDir = Path.GetDirectoryName(externalWorkbookPath) ?? Environment.CurrentDirectory;
            Directory.CreateDirectory(externalDir);

            // Save the external workbook
            externalWb.Save(externalWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"External workbook created at: {externalWorkbookPath}");

            // ------------------------------------------------------------
            // Step 2: Create the main workbook that will hold the workbook‑scoped named range
            // ------------------------------------------------------------
            Workbook mainWb = new Workbook();
            Worksheet mainSheet = mainWb.Worksheets[0];
            mainSheet.Name = "MainSheet";

            // Optional: put a description cell
            mainSheet.Cells["A1"].PutValue("Named range pointing to external workbook");

            // ------------------------------------------------------------
            // Step 3: Define the external reference string
            // ------------------------------------------------------------
            // The reference must follow Excel's external reference syntax:
            // ='[FileName]SheetName'!$StartCell:$EndCell
            string externalFileName = Path.GetFileName(externalWorkbookPath); // only the file name, not full path
            string externalReference = $"='[{externalFileName}]Sheet1'!$A$1:$B$10";

            // ------------------------------------------------------------
            // Step 4: Add a workbook‑scoped named range that points to the external workbook
            // ------------------------------------------------------------
            // Add the name first, then set its RefersTo property
            int nameIdx = mainWb.Worksheets.Names.Add("ExternalDataRange");
            Name addedName = mainWb.Worksheets.Names[nameIdx];
            addedName.RefersTo = externalReference;
            Console.WriteLine($"Workbook‑scoped named range '{addedName.Text}' added, refers to: {addedName.RefersTo}");

            // ------------------------------------------------------------
            // Step 5: Save the main workbook
            // ------------------------------------------------------------
            string mainDir = Path.GetDirectoryName(mainWorkbookPath) ?? Environment.CurrentDirectory;
            Directory.CreateDirectory(mainDir);
            mainWb.Save(mainWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Main workbook saved at: {mainWorkbookPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
