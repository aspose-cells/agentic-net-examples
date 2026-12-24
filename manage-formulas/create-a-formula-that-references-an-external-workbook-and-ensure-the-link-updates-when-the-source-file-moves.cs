using System;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a source workbook with some data and save it.
            // -----------------------------------------------------------------
            string baseDir = Directory.GetCurrentDirectory();

            string sourceFolder = Path.Combine(baseDir, "SourceFolder");
            Directory.CreateDirectory(sourceFolder);
            string sourceFileName = "Source.xlsx";
            string sourceFilePath = Path.Combine(sourceFolder, sourceFileName);

            Workbook sourceWb = new Workbook();
            Worksheet sourceSheet = sourceWb.Worksheets[0];
            sourceSheet.Name = "Sheet1";
            sourceSheet.Cells["A1"].PutValue(12345); // sample value
            sourceWb.Save(sourceFilePath);
            Console.WriteLine($"Source workbook created at: {sourceFilePath}");

            // -----------------------------------------------------------------
            // 2. Create a destination workbook that references the source workbook.
            // -----------------------------------------------------------------
            string destFolder = Path.Combine(baseDir, "DestFolder");
            Directory.CreateDirectory(destFolder);
            string destFileName = "Destination.xlsx";
            string destFilePath = Path.Combine(destFolder, destFileName);

            Workbook destWb = new Workbook();
            Worksheet destSheet = destWb.Worksheets[0];
            destSheet.Name = "DestSheet";

            // Add an external link entry. The DataSource can be just the file name;
            // the AbsolutePath property of the destination workbook will resolve it.
            destWb.Worksheets.ExternalLinks.Add(sourceFileName, new string[] { "Sheet1!A1" });

            // Set a formula that points to the external workbook.
            // Note the syntax: ='[FileName]SheetName'!CellReference
            destSheet.Cells["A1"].Formula = $"='[{sourceFileName}]Sheet1'!A1";

            // Save the destination workbook before moving the source.
            destWb.Save(destFilePath);
            Console.WriteLine($"Destination workbook created at: {destFilePath}");

            // -----------------------------------------------------------------
            // 3. Simulate moving the source workbook to a new location.
            // -----------------------------------------------------------------
            string newSourceFolder = Path.Combine(baseDir, "NewSourceFolder");
            Directory.CreateDirectory(newSourceFolder);
            string newSourceFilePath = Path.Combine(newSourceFolder, sourceFileName);

            // Move the file.
            File.Move(sourceFilePath, newSourceFilePath);
            Console.WriteLine($"Source workbook moved to: {newSourceFilePath}");

            // -----------------------------------------------------------------
            // 4. Update the destination workbook so the external link resolves
            //    to the new location.
            // -----------------------------------------------------------------
            // Set the AbsolutePath to the folder that now contains the source file.
            destWb.AbsolutePath = newSourceFolder;

            // Load the moved source workbook (required for UpdateLinkedDataSource).
            Workbook movedSourceWb = new Workbook(newSourceFilePath);

            // Update linked data sources.
            destWb.UpdateLinkedDataSource(new Workbook[] { movedSourceWb });

            // Recalculate formulas to fetch the latest value.
            destWb.CalculateFormula();

            // Retrieve the updated value.
            object linkedValue = destSheet.Cells["A1"].Value;
            Console.WriteLine($"After updating link, Destination!A1 = {linkedValue}");

            // Save the updated destination workbook.
            string updatedDestPath = Path.Combine(destFolder, "Destination_Updated.xlsx");
            destWb.Save(updatedDestPath);
            Console.WriteLine($"Updated destination workbook saved at: {updatedDestPath}");

            // Clean up objects.
            sourceWb.Dispose();
            destWb.Dispose();
            movedSourceWb.Dispose();
        }
    }
}