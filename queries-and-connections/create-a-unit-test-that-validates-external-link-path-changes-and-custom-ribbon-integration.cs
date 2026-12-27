using System;
using System.IO;
using System.Text;
using System.Xml;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace AsposeCellsExternalLinkAndRibbonTest
{
    class Program
    {
        static void Main(string[] args)
        {
            Console.WriteLine("Starting Aspose.Cells External Link Path Change Test...");
            try
            {
                ExternalLinkPathChangeTest();
                Console.WriteLine("External Link Path Change Test completed.\n");
            }
            catch (Exception ex)
            {
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine($"External Link Path Change Test failed: {ex.Message}");
                Console.ResetColor();
            }

            Console.WriteLine("Starting Aspose.Cells Custom Ribbon Integration Test...");
            try
            {
                CustomRibbonIntegrationTest();
                Console.WriteLine("Custom Ribbon Integration Test completed.\n");
            }
            catch (Exception ex)
            {
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine($"Custom Ribbon Integration Test failed: {ex.Message}");
                Console.ResetColor();
            }

            Console.WriteLine("All tests finished. Press any key to exit.");
            Console.ReadKey();
        }

        /// <summary>
        /// Validates that an external link's DataSource can be changed,
        /// saved, and reloaded correctly.
        /// </summary>
        static void ExternalLinkPathChangeTest()
        {
            // Create a temporary working folder
            string tempRoot = Path.Combine(Path.GetTempPath(), "AsposeCellsTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempRoot);

            try
            {
                // -----------------------------------------------------------------
                // Step 1: Create a source workbook (the external data source)
                // -----------------------------------------------------------------
                string sourcePath = Path.Combine(tempRoot, "SourceWorkbook.xlsx");
                using (Workbook sourceWb = new Workbook())
                {
                    Worksheet srcSheet = sourceWb.Worksheets[0];
                    srcSheet.Name = "DataSheet";
                    srcSheet.Cells["A1"].PutValue("External Value");
                    srcSheet.Cells["A2"].PutValue(12345);
                    sourceWb.Save(sourcePath, SaveFormat.Xlsx);
                }

                // -----------------------------------------------------------------
                // Step 2: Create a main workbook that links to the source workbook
                // -----------------------------------------------------------------
                string mainPath = Path.Combine(tempRoot, "MainWorkbook.xlsx");
                using (Workbook mainWb = new Workbook())
                {
                    // Add an external link pointing to the source workbook
                    ExternalLinkCollection extLinks = mainWb.Worksheets.ExternalLinks;
                    extLinks.Add(sourcePath, new[] { "DataSheet!A1" });

                    // Verify the external link was added
                    Assert.AreEqual(1, extLinks.Count, "External link count should be 1 after addition.");
                    string originalDataSource = extLinks[0].DataSource;
                    Assert.AreEqual(sourcePath, originalDataSource, "Initial DataSource should match the source file path.");

                    // -----------------------------------------------------------------
                    // Step 3: Change the external link's DataSource to a new path
                    // -----------------------------------------------------------------
                    string newSourcePath = Path.Combine(tempRoot, "RenamedSource.xlsx");
                    File.Copy(sourcePath, newSourcePath, true); // Simulate moving the file
                    extLinks[0].DataSource = newSourcePath;

                    // Verify the change in memory
                    Assert.AreEqual(newSourcePath, extLinks[0].DataSource, "DataSource should reflect the new path after change.");

                    // Save the main workbook
                    mainWb.Save(mainPath, SaveFormat.Xlsx);
                }

                // -----------------------------------------------------------------
                // Step 4: Reload the main workbook and verify persisted change
                // -----------------------------------------------------------------
                if (!File.Exists(mainPath))
                    throw new FileNotFoundException("Main workbook was not saved correctly.", mainPath);

                using (Workbook reloadedMain = new Workbook(mainPath))
                {
                    ExternalLinkCollection reloadedLinks = reloadedMain.Worksheets.ExternalLinks;
                    Assert.AreEqual(1, reloadedLinks.Count, "Reloaded workbook should still contain one external link.");
                    string persistedDataSource = reloadedLinks[0].DataSource;
                    string expectedPath = Path.Combine(tempRoot, "RenamedSource.xlsx");
                    Assert.AreEqual(expectedPath, persistedDataSource, "Persisted DataSource should match the new path.");

                    // Load the external workbook and update linked data source
                    if (!File.Exists(expectedPath))
                        throw new FileNotFoundException("Renamed source workbook not found.", expectedPath);

                    using (Workbook externalWb = new Workbook(expectedPath))
                    {
                        reloadedMain.UpdateLinkedDataSource(new[] { externalWb });
                        reloadedMain.CalculateFormula();
                        string linkedValue = reloadedMain.Worksheets[0].Cells["A1"].StringValue;
                        Assert.AreEqual("External Value", linkedValue, "Linked cell should contain the value from the external workbook.");
                    }
                }

                Console.WriteLine("ExternalLinkPathChangeTest passed.");
            }
            finally
            {
                // Clean up temporary files and folder
                try { Directory.Delete(tempRoot, true); } catch { /* ignore cleanup errors */ }
            }
        }

        /// <summary>
        /// Validates that a custom ribbon XML part can be added to a workbook
        /// and retrieved after saving.
        /// </summary>
        static void CustomRibbonIntegrationTest()
        {
            // Create a temporary working folder
            string tempRoot = Path.Combine(Path.GetTempPath(), "AsposeCellsRibbonTest_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempRoot);

            try
            {
                string workbookPath = Path.Combine(tempRoot, "RibbonWorkbook.xlsx");

                // -----------------------------------------------------------------
                // Step 1: Create a workbook and add a custom UI (ribbon) XML part
                // -----------------------------------------------------------------
                using (Workbook wb = new Workbook())
                {
                    // Sample custom ribbon XML (Office 2007+ customUI part)
                    string ribbonXml = @"
<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">
  <ribbon>
    <tabs>
      <tab id=""customTab"" label=""My Custom Tab"">
        <group id=""customGroup"" label=""My Group"">
          <button id=""customButton"" label=""Click Me"" onAction=""OnButtonClick""/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

                    // Add the custom XML part (data as byte[]). The ID will be set manually.
                    int partIndex = wb.CustomXmlParts.Add(Encoding.UTF8.GetBytes(ribbonXml), null);
                    CustomXmlPart part = wb.CustomXmlParts[partIndex];
                    part.ID = "customUI";

                    // Verify that the part was added
                    Assert.IsTrue(wb.CustomXmlParts.SelectByID("customUI") != null, "Custom XML part with ID 'customUI' should exist.");

                    // Save the workbook
                    wb.Save(workbookPath, SaveFormat.Xlsx);
                }

                // -----------------------------------------------------------------
                // Step 2: Reload the workbook and verify the custom ribbon XML
                // -----------------------------------------------------------------
                if (!File.Exists(workbookPath))
                    throw new FileNotFoundException("Workbook with custom ribbon was not saved correctly.", workbookPath);

                using (Workbook reloadedWb = new Workbook(workbookPath))
                {
                    // Retrieve the custom XML part by its ID
                    CustomXmlPart ribbonPart = reloadedWb.CustomXmlParts.SelectByID("customUI");
                    Assert.IsNotNull(ribbonPart, "Custom XML part 'customUI' should be present after reload.");

                    string loadedXml = Encoding.UTF8.GetString(ribbonPart.Data);
                    Assert.IsTrue(loadedXml.Contains("customTab"), "Loaded ribbon XML should contain the custom tab ID.");
                    Assert.IsTrue(loadedXml.Contains("customButton"), "Loaded ribbon XML should contain the custom button ID.");

                    // Ensure the XML is well‑formed
                    XmlDocument doc = new XmlDocument();
                    doc.LoadXml(loadedXml); // Will throw if malformed

                    Console.WriteLine("Custom ribbon XML part successfully validated.");
                }

                Console.WriteLine("CustomRibbonIntegrationTest passed.");
            }
            finally
            {
                // Clean up temporary files and folder
                try { Directory.Delete(tempRoot, true); } catch { /* ignore cleanup errors */ }
            }
        }
    }

    // Minimal MSTest‑style Assert implementation for console execution.
    static class Assert
    {
        public static void AreEqual<T>(T expected, T actual, string message = "")
        {
            if (!object.Equals(expected, actual))
                ThrowFailure($"Assert.AreEqual Failed. Expected:<{expected}>. Actual:<{actual}>. {message}");
        }

        public static void IsTrue(bool condition, string message = "")
        {
            if (!condition)
                ThrowFailure($"Assert.IsTrue Failed. {message}");
        }

        public static void IsFalse(bool condition, string message = "")
        {
            if (condition)
                ThrowFailure($"Assert.IsFalse Failed. {message}");
        }

        public static void IsNotNull(object obj, string message = "")
        {
            if (obj == null)
                ThrowFailure($"Assert.IsNotNull Failed. {message}");
        }

        public static void IsNull(object obj, string message = "")
        {
            if (obj != null)
                ThrowFailure($"Assert.IsNull Failed. {message}");
        }

        private static void ThrowFailure(string message)
        {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine(message);
            Console.ResetColor();
            throw new InvalidOperationException(message);
        }
    }
}