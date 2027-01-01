// Title: Setting a relative external link path and testing workbook portability with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set external link to relative file path | How to make Excel workbooks portable when using external links in Aspose.Cells | Using AbsolutePath property to resolve external workbook links after moving files in .NET | Add external link with relative datasource using ExternalLinkCollection in C# | Recalculate formulas after copying folder containing linked Excel files with Aspose.Cells
// Tags: Aspose.Cells relative link configuration | Workbook AbsolutePath for external link resolution | ExternalLinkCollection add relative datasource | Recalculate formulas after moving linked workbook | C# portable Excel workbook with external links

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalLinkPathDemo
{
    // The example creates an external workbook, adds a relative external link in a main workbook via ExternalLinkCollection, sets the workbook's AbsolutePath, saves both files, copies the folder to a new location, reopens the main workbook, updates AbsolutePath, recalculates formulas, and verifies that the linked value remains correct, demonstrating workbook portability.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare a temporary working directory
            // -----------------------------------------------------------------
            string baseDir = Path.Combine(Directory.GetCurrentDirectory(), "TestData");
            if (Directory.Exists(baseDir))
                Directory.Delete(baseDir, true);
            Directory.CreateDirectory(baseDir);

            // -----------------------------------------------------------------
            // 2. Create the external workbook (the data source)
            // -----------------------------------------------------------------
            string externalFileName = "External.xlsx";
            string externalFullPath = Path.Combine(baseDir, externalFileName);
            Workbook externalWb = new Workbook();
            Worksheet extSheet = externalWb.Worksheets[0];
            extSheet.Name = "Sheet1";
            extSheet.Cells["A1"].PutValue("External Value");
            externalWb.Save(externalFullPath, SaveFormat.Xlsx);
            Console.WriteLine($"Created external workbook at: {externalFullPath}");

            // -----------------------------------------------------------------
            // 3. Create the main workbook that will reference the external one
            // -----------------------------------------------------------------
            string mainFileName = "Main.xlsx";
            string mainFullPath = Path.Combine(baseDir, mainFileName);
            Workbook mainWb = new Workbook();
            Worksheet mainSheet = mainWb.Worksheets[0];
            mainSheet.Name = "MainSheet";

            // Add a formula that refers to the external workbook
            // The formula uses the external file name only (relative reference)
            mainSheet.Cells["A1"].Formula = $"='[External.xlsx]Sheet1'!A1";

            // Add an explicit external link entry (required for portable path handling)
            // The DataSource is set to a relative path (just the file name)
            ExternalLinkCollection extLinks = mainWb.Worksheets.ExternalLinks;
            extLinks.Add(externalFileName, new string[] { "Sheet1!A1" });

            // Set the workbook's AbsolutePath to the folder that contains the files.
            // This tells Aspose.Cells how to resolve the relative DataSource.
            mainWb.AbsolutePath = baseDir;

            // Save the main workbook
            mainWb.Save(mainFullPath, SaveFormat.Xlsx);
            Console.WriteLine($"Created main workbook at: {mainFullPath}");

            // -----------------------------------------------------------------
            // 4. Verify that the link works before moving the folder
            // -----------------------------------------------------------------
            mainWb.CalculateFormula();
            Console.WriteLine($"Before moving: Main!A1 = {mainSheet.Cells["A1"].StringValue}");

            // -----------------------------------------------------------------
            // 5. Simulate portability: copy the whole folder to a new location
            // -----------------------------------------------------------------
            string portableDir = Path.Combine(Directory.GetCurrentDirectory(), "PortableTest");
            if (Directory.Exists(portableDir))
                Directory.Delete(portableDir, true);
            CopyDirectory(baseDir, portableDir);
            Console.WriteLine($"Copied workbook folder to portable location: {portableDir}");

            // -----------------------------------------------------------------
            // 6. Open the main workbook from the new location and re‑resolve the link
            // -----------------------------------------------------------------
            string portableMainPath = Path.Combine(portableDir, mainFileName);
            Workbook portableMainWb = new Workbook(portableMainPath);
            // Update AbsolutePath so the relative link points to the new folder
            portableMainWb.AbsolutePath = portableDir;

            // Re‑calculate formulas to pull the latest value from the external workbook
            portableMainWb.CalculateFormula();

            string linkedValue = portableMainWb.Worksheets[0].Cells["A1"].StringValue;
            Console.WriteLine($"After moving: Main!A1 = {linkedValue}");

            // -----------------------------------------------------------------
            // 7. Clean up (optional)
            // -----------------------------------------------------------------
            // Directory.Delete(baseDir, true);
            // Directory.Delete(portableDir, true);
        }

        private static void CopyDirectory(string sourceDir, string destDir)
        {
            Directory.CreateDirectory(destDir);
            foreach (string filePath in Directory.GetFiles(sourceDir))
            {
                string destFile = Path.Combine(destDir, Path.GetFileName(filePath));
                File.Copy(filePath, destFile, true);
            }

            foreach (string subDir in Directory.GetDirectories(sourceDir))
            {
                string destSubDir = Path.Combine(destDir, Path.GetFileName(subDir));
                CopyDirectory(subDir, destSubDir);
            }
        }
    }
}
