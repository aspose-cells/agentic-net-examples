using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Prepare sample files
            // -----------------------------------------------------------------
            string demoFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsDemo");
            Directory.CreateDirectory(demoFolder);

            string externalWorkbookPath = Path.Combine(demoFolder, "external.xlsx");
            string sourceWorkbookPath   = Path.Combine(demoFolder, "source.xlsx");
            string updatedWorkbookPath  = Path.Combine(demoFolder, "source_updated.xlsx");

            // -----------------------------------------------------------------
            // 2. Create the external workbook (the target of the link)
            // -----------------------------------------------------------------
            var externalWb = new Workbook();
            var extSheet = externalWb.Worksheets[0];
            extSheet.Name = "Sheet1";
            extSheet.Cells["A1"].PutValue("Hello from external workbook!");
            externalWb.Save(externalWorkbookPath);
            Console.WriteLine($"Created external workbook at: {externalWorkbookPath}");

            // -----------------------------------------------------------------
            // 3. Create a source workbook that contains an external link to the file above
            // -----------------------------------------------------------------
            var sourceWb = new Workbook();
            var srcSheet = sourceWb.Worksheets[0];
            srcSheet.Name = "Sheet1";

            // Insert a formula that links to the external workbook
            srcSheet.Cells["A1"].Formula = $"='[external.xlsx]Sheet1'!A1";

            sourceWb.Save(sourceWorkbookPath);
            Console.WriteLine($"Created source workbook with external link at: {sourceWorkbookPath}");

            // -----------------------------------------------------------------
            // 4. Open the source workbook and change the external link path programmatically
            // -----------------------------------------------------------------
            if (!File.Exists(sourceWorkbookPath))
            {
                Console.WriteLine("Source workbook not found. Exiting.");
                return;
            }

            var wbToModify = new Workbook(sourceWorkbookPath);

            // Verify that the workbook actually contains external links
            ExternalLinkCollection externalLinks = wbToModify.Worksheets.ExternalLinks;
            if (externalLinks.Count == 0)
            {
                Console.WriteLine("No external links found in the workbook. Exiting.");
                return;
            }

            // Display original link(s)
            for (int i = 0; i < externalLinks.Count; i++)
                Console.WriteLine($"Original External Link [{i}]: {externalLinks[i].DataSource}");

            // Define the new path (could be a different folder or a renamed file)
            string newExternalPath = Path.Combine(demoFolder, "updated_external.xlsx");

            // Copy the original external workbook to the new location/name
            File.Copy(externalWorkbookPath, newExternalPath, overwrite: true);
            Console.WriteLine($"Copied external workbook to new location: {newExternalPath}");

            // Update each external link's DataSource property
            for (int i = 0; i < externalLinks.Count; i++)
            {
                externalLinks[i].DataSource = newExternalPath;
                Console.WriteLine($"Updated External Link [{i}] to: {externalLinks[i].DataSource}");
            }

            // -----------------------------------------------------------------
            // 5. Add a custom Ribbon (UI) to the workbook
            // -----------------------------------------------------------------
            string customUIXml = @"
<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">
  <ribbon>
    <tabs>
      <tab id=""MyCustomTab"" label=""My Custom Tab"">
        <group id=""MyGroup"" label=""Demo Group"">
          <button id=""MyButton"" label=""Say Hello"" size=""large"" 
                  onAction=""OnMyButtonClick"" 
                  imageMso=""HappyFace""/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

            // Convert XML string to byte array and add as a custom XML part
            byte[] uiData = Encoding.UTF8.GetBytes(customUIXml);
            int partIndex = wbToModify.CustomXmlParts.Add(uiData, null);
            CustomXmlPart uiPart = wbToModify.CustomXmlParts[partIndex];
            uiPart.ID = "customUI"; // Identifier used by Excel for ribbon customizations
            Console.WriteLine("Custom Ribbon UI added to the workbook.");

            // -----------------------------------------------------------------
            // 6. Save the modified workbook
            // -----------------------------------------------------------------
            wbToModify.Save(updatedWorkbookPath);
            Console.WriteLine($"Modified workbook saved at: {updatedWorkbookPath}");

            // -----------------------------------------------------------------
            // 7. Verify the changes (optional quick check)
            // -----------------------------------------------------------------
            if (File.Exists(updatedWorkbookPath))
            {
                var verificationWb = new Workbook(updatedWorkbookPath);
                Console.WriteLine("Verification:");
                Console.WriteLine($" - External link count: {verificationWb.Worksheets.ExternalLinks.Count}");
                if (verificationWb.Worksheets.ExternalLinks.Count > 0)
                    Console.WriteLine($" - First external link path: {verificationWb.Worksheets.ExternalLinks[0].DataSource}");

                Console.WriteLine($" - Custom XML parts count: {verificationWb.CustomXmlParts.Count}");
                foreach (var part in verificationWb.CustomXmlParts)
                    Console.WriteLine($"   * Part ID: {part.ID}");
            }

            Console.WriteLine("Demo completed successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}