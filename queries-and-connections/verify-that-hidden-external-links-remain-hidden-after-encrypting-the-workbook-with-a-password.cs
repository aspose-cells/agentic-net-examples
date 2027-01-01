using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

class Program
{
    static void Main()
    {
        try
        {
            // Paths for the intermediate and final files
            string originalPath = Path.Combine(Directory.GetCurrentDirectory(), "HiddenExternalLink.xlsx");
            string encryptedPath = Path.Combine(Directory.GetCurrentDirectory(), "EncryptedHiddenExternalLink.xlsx");
            string externalWorkbookPath = Path.Combine(Directory.GetCurrentDirectory(), "ExternalSource.xlsx");
            string password = "SecretPwd123";

            // ------------------------------------------------------------
            // Step 1: Create an external source workbook (the target of the link)
            // ------------------------------------------------------------
            CreateExternalSourceWorkbook(externalWorkbookPath);

            // ------------------------------------------------------------
            // Step 2: Create a workbook with a hidden worksheet that contains an external link
            // ------------------------------------------------------------
            Workbook wb = new Workbook();

            // Add a hidden worksheet
            Worksheet hiddenSheet = wb.Worksheets[wb.Worksheets.Add()];
            hiddenSheet.Name = "HiddenLinkSheet";
            hiddenSheet.IsVisible = false; // hide the sheet

            // Put a formula that references the external workbook
            // Example: =SUM('[ExternalSource.xlsx]Sheet1'!A1:A3)
            string formula = $"=SUM('[{Path.GetFileName(externalWorkbookPath)}]Sheet1'!A1:A3)";
            hiddenSheet.Cells["A1"].Formula = formula;

            // Save the workbook (without encryption) to inspect the external link
            wb.Save(originalPath, SaveFormat.Xlsx);
            Console.WriteLine($"Created workbook with hidden external link: {originalPath}");

            // Verify that the external link is present
            VerifyExternalLinks(wb, "Before encryption");

            // ------------------------------------------------------------
            // Step 3: Encrypt the workbook with a password
            // ------------------------------------------------------------
            // Set the password for opening the workbook
            wb.Settings.Password = password;
            wb.Save(encryptedPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook encrypted and saved to: {encryptedPath}");

            // ------------------------------------------------------------
            // Step 4: Load the encrypted workbook using the password
            // ------------------------------------------------------------
            LoadOptions loadOptions = new LoadOptions { Password = password };
            if (!File.Exists(encryptedPath))
                throw new FileNotFoundException("Encrypted workbook not found.", encryptedPath);

            Workbook encryptedWb = new Workbook(encryptedPath, loadOptions);
            Console.WriteLine("Encrypted workbook loaded successfully.");

            // ------------------------------------------------------------
            // Step 5: Verify that the hidden worksheet is still hidden
            // ------------------------------------------------------------
            Worksheet loadedHiddenSheet = encryptedWb.Worksheets["HiddenLinkSheet"];
            if (loadedHiddenSheet == null)
            {
                Console.WriteLine("ERROR: Hidden worksheet could not be found after decryption.");
            }
            else
            {
                Console.WriteLine($"Hidden worksheet visibility after decryption: {(loadedHiddenSheet.IsVisible ? "Visible" : "Hidden")}");
            }

            // ------------------------------------------------------------
            // Step 6: Verify that the external link is still present
            // ------------------------------------------------------------
            VerifyExternalLinks(encryptedWb, "After decryption");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <summary>
    /// Creates a simple external workbook that will be referenced by the main workbook.
    /// </summary>
    static void CreateExternalSourceWorkbook(string path)
    {
        try
        {
            Workbook extWb = new Workbook();
            Worksheet sheet = extWb.Worksheets[0];
            sheet.Name = "Sheet1";
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);
            sheet.Cells["A3"].PutValue(30);
            extWb.Save(path, SaveFormat.Xlsx);
            Console.WriteLine($"External source workbook created at: {path}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create external source workbook: {ex.Message}");
            throw;
        }
    }

    /// <summary>
    /// Checks and prints information about external links in the given workbook.
    /// </summary>
    static void VerifyExternalLinks(Workbook wb, string context)
    {
        try
        {
            ExternalLinkCollection links = wb.Worksheets.ExternalLinks;
            Console.WriteLine($"--- {context}: External Links Verification ---");
            if (links == null || links.Count == 0)
            {
                Console.WriteLine("No external links found.");
                return;
            }

            for (int i = 0; i < links.Count; i++)
            {
                ExternalLink link = links[i];
                Console.WriteLine($"Link #{i + 1}:");
                Console.WriteLine($"  DataSource: {link.DataSource}");
            }
            Console.WriteLine($"--- End of {context} verification ---");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while verifying external links ({context}): {ex.Message}");
        }
    }
}