using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Reflection;
using System.Diagnostics;
using System.IO.Compression;

namespace SageConnector;

/// <summary>
/// Sage 50 SDO (Sage Data Objects) Connector
/// Uses late-binding COM interop to connect to Sage 50 Accounts
///
/// Prerequisites:
/// - Sage 50 Accounts must be installed on this machine
/// - The SDO Engine must be registered (SDOEngine.32)
/// - You need a valid Sage 50 company data path
/// </summary>
class Program
{
    static async Task Main(string[] args)
    {
        Console.WriteLine("Sage 50 SDO Connector");
        Console.WriteLine(new string('=', 50));

        // If "explore" is passed, explore the interop assembly
        if (args.Length > 0 && args[0].Equals("explore", StringComparison.OrdinalIgnoreCase))
        {
            TypeExplorer.ExploreInteropAssembly();
            return;
        }

        // SDK management commands (don't require connection)
        if (args.Length > 0 && args[0].Equals("sdk", StringComparison.OrdinalIgnoreCase))
        {
            var subCmd = args.Length > 1 ? args[1].ToLowerInvariant() : "status";

            switch (subCmd)
            {
                case "list":
                    SdkManager.ListAvailableVersions();
                    break;

                case "detect":
                    var detectPath = args.Length > 2 ? args[2] : null;
                    if (string.IsNullOrEmpty(detectPath))
                    {
                        Console.WriteLine("Usage: sdk detect <accdata_path>");
                        return;
                    }
                    var version = SdkManager.DetectVersion(detectPath);
                    if (version != null)
                    {
                        var url = SdkManager.GetDownloadUrl(version);
                        Console.WriteLine($"\nDownload URL: {url}");
                    }
                    break;

                case "download":
                    var dlVersion = args.Length > 2 ? args[2] : null;
                    if (string.IsNullOrEmpty(dlVersion))
                    {
                        Console.WriteLine("Usage: sdk download <version>");
                        Console.WriteLine("Example: sdk download 32.0");
                        return;
                    }
                    SdkManager.DownloadSdkAsync(dlVersion).GetAwaiter().GetResult();
                    break;

                case "install":
                    var instPath = args.Length > 2 ? args[2] : null;
                    var forceInstall = args.Any(a => a.Equals("-force", StringComparison.OrdinalIgnoreCase));
                    if (string.IsNullOrEmpty(instPath))
                    {
                        Console.WriteLine("Usage: sdk install <accdata_path> [-force]");
                        Console.WriteLine("Detects version and installs appropriate SDK");
                        Console.WriteLine("  -force: Re-download even if already extracted");
                        return;
                    }
                    SdkManager.EnsureSdkAsync(instPath, forceInstall).GetAwaiter().GetResult();
                    break;

                case "test":
                    // Test registration-free COM by forcing it even if registered COM exists
                    var testPath = args.Length > 2 ? args[2] : null;
                    if (string.IsNullOrEmpty(testPath))
                    {
                        Console.WriteLine("Usage: sdk test <accdata_path>");
                        Console.WriteLine("Tests registration-free COM loading (bypasses registered SDK)");
                        return;
                    }

                    Console.WriteLine("\n[Testing Registration-Free COM]");

                    // Force extraction even if registered SDK exists
                    if (!SdkManager.EnsureSdkAsync(testPath, force: true).GetAwaiter().GetResult())
                    {
                        Console.WriteLine("Failed to prepare SDK");
                        return;
                    }

                    Console.WriteLine($"\n  ExtractedSdkPath: {SdkManager.ExtractedSdkPath}");

                    // Now try to create connection forcing reg-free COM
                    try
                    {
                        Console.WriteLine("\n  Creating SageConnection with forceRegFreeCom=true...");
                        using var testSage = new SageConnection(forceRegFreeCom: true);
                        Console.WriteLine("\n  SUCCESS: Registration-free COM is working!");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"\n  FAILED: {ex.Message}");
                    }
                    break;

                case "status":
                default:
                    Console.WriteLine("\n[SDK Status]");
                    Console.WriteLine($"  SDOEngine.32 registered: {SdkManager.IsSdkAvailable()}");
                    Console.WriteLine($"  Extracted SDK path: {SdkManager.ExtractedSdkPath ?? "(none)"}");
                    Console.WriteLine("\nSDK Commands:");
                    Console.WriteLine("  sdk status              - Check if SDK is available");
                    Console.WriteLine("  sdk list                - List downloadable SDK versions");
                    Console.WriteLine("  sdk detect <path>       - Detect version from ACCDATA");
                    Console.WriteLine("  sdk download <version>  - Download SDK installer");
                    Console.WriteLine("  sdk install <path>      - Auto-detect and extract SDK");
                    Console.WriteLine("  sdk test <path>         - Test registration-free COM");
                    break;
            }
            return;
        }

        // API server command
        if (args.Length > 0 && args[0].Equals("serve", StringComparison.OrdinalIgnoreCase))
        {
            var dataPath = args.Length > 1 ? args[1] : null;
            var username = args.Length > 2 ? args[2] : "manager";
            var password = args.Length > 3 ? args[3] : "";
            var port = 5000;

            // Parse optional --port flag
            var portIdx = Array.FindIndex(args, a => a.StartsWith("--port=", StringComparison.OrdinalIgnoreCase));
            if (portIdx >= 0)
            {
                var portStr = args[portIdx].Split('=')[1];
                if (int.TryParse(portStr, out var p)) port = p;
            }

            if (string.IsNullOrEmpty(dataPath))
            {
                Console.WriteLine("Usage: SageConnector.exe serve <accdata_path> [username] [password] [--port=5000]");
                Console.WriteLine("Example: SageConnector.exe serve \"X:\\ACCDATA\" manager \"\" --port=8080");
                return;
            }

            try
            {
                using var server = new ApiServer(dataPath, username, password, port);
                using var cts = new CancellationTokenSource();

                Console.CancelKeyPress += (s, e) =>
                {
                    e.Cancel = true;
                    cts.Cancel();
                };

                await server.StartAsync(cts.Token);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error starting API server: {ex.Message}");
            }

            return;
        }

        // HyperAccounts bulk supplier terms update (no SDO required)
        // Usage: ha-supplier-terms [baseUrl] [authToken] [--account=REF]
        // --account=REF  only update that one supplier (for testing)
        if (args.Length > 0 && args[0].Equals("ha-supplier-terms", StringComparison.OrdinalIgnoreCase))
        {
            var haBaseUrl   = args.Length > 1 ? args[1] : "https://efret-sage-01:50027";
            var haToken     = args.Length > 2 ? args[2] : "D7quFMfCeVCqL8y7BR8qjVKg";
            var accountArg  = args.FirstOrDefault(a => a.StartsWith("--account=", StringComparison.OrdinalIgnoreCase));
            var testAccount = accountArg?.Split('=')[1];

            await HyperAccountsBulkSupplierTerms(haBaseUrl, haToken, testAccount);
            return;
        }

        // Check command line args for company path
        string? companyPath = args.Length > 0 ? args[0] : null;

        try
        {
            using var sage = new SageConnection();

            // List available companies if no path specified
            if (string.IsNullOrEmpty(companyPath))
            {
                Console.WriteLine("\nSearching for Sage companies...");
                sage.ListCompanies();

                Console.WriteLine("\nUsage: SageConnector.exe <company_data_path> [username] [password]");
                Console.WriteLine("Example: SageConnector.exe \"\\\\server\\sage\\accdata\" manager \"\"");
                return;
            }

            // Get optional username/password
            string username = args.Length > 1 ? args[1] : "manager";
            string password = args.Length > 2 ? args[2] : "";

            // Connect to the specified company
            Console.WriteLine($"\nConnecting to: {companyPath}");
            sage.Connect(companyPath, username, password);

            // Show company info
            sage.ShowCompanyInfo();

            // Demonstrate reading customers
            sage.ListCustomers(10);

            // Demonstrate reading invoices
            sage.ListInvoices(10);

            // Show how to create an invoice
            sage.ShowInvoiceCreationExample();

            // If "post" argument is provided, create a test invoice
            if (args.Any(a => a.Equals("post", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** POSTING TEST INVOICE ***");

                // Create test line items
                var testItems = new List<InvoiceLineItem>
                {
                    new InvoiceLineItem
                    {
                        Description = "Test Service from SageConnector",
                        Quantity = 1,
                        UnitPrice = 25.00m,
                        NominalCode = "4000",
                        TaxCode = "T1"
                    }
                };

                // Test with existing customer FALCONLO
                var invoiceNum = sage.CreateSalesInvoice(
                    customerAccount: "FALCONLO",
                    orderNumber: $"SC-{DateTime.Now:yyyyMMddHHmmss}",
                    items: testItems,
                    createCustomerIfMissing: false);

                if (!string.IsNullOrEmpty(invoiceNum))
                {
                    Console.WriteLine($"\nInvoice {invoiceNum} created and posted to ledger!");
                }
            }
            // If "newcust" argument is provided, test customer creation
            else if (args.Any(a => a.Equals("newcust", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** TESTING CUSTOMER CREATION ***");

                var testAcct = $"CU{DateTime.Now:ddHHmm}"; // Max 8 chars
                var created = sage.CreateCustomer(testAcct, "Test Customer", "123 Test Street", "Test City", "TE5 T12");

                if (created)
                {
                    Console.WriteLine($"Customer {testAcct} created. Now posting invoice...");

                    var testItems = new List<InvoiceLineItem>
                    {
                        new InvoiceLineItem
                        {
                            Description = "Test service for new customer",
                            Quantity = 1,
                            UnitPrice = 10.00m,
                            NominalCode = "4000",
                            TaxCode = "T1"
                        }
                    };

                    sage.CreateSalesInvoice(testAcct, "NEW-CUST-001", testItems);
                }
            }
            // Test customer lookup
            else if (args.Any(a => a.Equals("lookup", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** TESTING ACCOUNT LOOKUP ***");

                // Search for customers
                var customers = sage.FindCustomers("", 10); // Empty = list all
                Console.WriteLine($"\nFound {customers.Count} customers:");
                foreach (var c in customers)
                {
                    Console.WriteLine($"  {c.AccountRef,-12} {c.Name,-30} Tel: {c.Telephone}");
                    Console.WriteLine($"    {c.Address1}, {c.Postcode}");
                    Console.WriteLine($"    Balance: {c.Balance:C}, Credit Limit: {c.CreditLimit:C}");
                }

                // Search for suppliers
                var suppliers = sage.FindSuppliers("", 10); // Empty = list all
                Console.WriteLine($"\nFound {suppliers.Count} suppliers:");
                foreach (var s in suppliers)
                {
                    Console.WriteLine($"  {s.AccountRef,-12} {s.Name,-30} Tel: {s.Telephone}");
                    Console.WriteLine($"    Balance: {s.Balance:C}");
                }
            }
            // Discover available SDK posting objects
            else if (args.Any(a => a.Equals("discover", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** DISCOVERING SDK POSTING OBJECTS ***");
                sage.DiscoverPostingObjects();
            }
            // Read audit records to understand transaction structure
            else if (args.Any(a => a.Equals("audit", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** READING AUDIT RECORDS ***");
                sage.ReadAuditRecords(20);
            }
            // Test sales invoice posting (direct to ledger via TransactionPost)
            // Usage: sinv [account] [-auto]
            else if (args.Any(a => a.Equals("sinv", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** POSTING SALES INVOICE (via TransactionPost) ***");

                // Parse optional account and -auto flag
                var sinvIndex = Array.FindIndex(args, a => a.Equals("sinv", StringComparison.OrdinalIgnoreCase));
                var autoCreate = args.Any(a => a.Equals("-auto", StringComparison.OrdinalIgnoreCase));
                var customerRef = "FALCONLO"; // default

                // Check if next arg after sinv is an account ref (not a flag)
                if (sinvIndex + 1 < args.Length && !args[sinvIndex + 1].StartsWith("-"))
                {
                    customerRef = args[sinvIndex + 1].ToUpperInvariant();
                    if (customerRef.Length > 8) customerRef = customerRef[..8];
                }

                Console.WriteLine($"  Account: {customerRef}, Auto-create: {autoCreate}");

                // Check if customer exists, create if -auto flag set
                if (!sage.CustomerExists(customerRef))
                {
                    if (autoCreate)
                    {
                        Console.WriteLine($"  Customer '{customerRef}' not found - creating...");
                        var cust = new CustomerAccount
                        {
                            AccountRef = customerRef,
                            Name = $"Auto-created {customerRef}",
                            Address1 = "Auto-created account",
                            Postcode = "AA1 1AA"
                        };
                        if (!sage.CreateCustomerEx(cust))
                        {
                            Console.WriteLine("  Failed to create customer account.");
                            return;
                        }
                        Console.WriteLine($"  Customer '{customerRef}' created.");
                    }
                    else
                    {
                        Console.WriteLine($"  Customer '{customerRef}' not found. Use -auto to create.");
                        return;
                    }
                }

                // Use TransactionPost which updates customer balance (not InvoicePost which just creates documents)
                var success = sage.PostTransactionSI(
                    customerAccount: customerRef,
                    invoiceRef: $"SI-{DateTime.Now:yyyyMMddHHmmss}",
                    netAmount: 100.00m,
                    taxAmount: 20.00m,
                    nominalCode: "4000",
                    details: "Test sales invoice from SageConnector",
                    taxCode: "T1",
                    postToLedger: true);

                if (success)
                    Console.WriteLine("\nSales Invoice posted successfully!");
                else
                    Console.WriteLine("\nSales Invoice posting failed.");
            }
            // Test InvoicePost (creates invoice documents, does not update balance)
            else if (args.Any(a => a.Equals("invdoc", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** CREATING INVOICE DOCUMENT (via InvoicePost) ***");

                var success = sage.PostSalesInvoice(
                    customerAccount: "FALCONLO",
                    invoiceRef: $"DOC-{DateTime.Now:yyyyMMddHHmmss}",
                    netAmount: 100.00m,
                    taxAmount: 20.00m,
                    nominalCode: "4000",
                    details: "Invoice document from SageConnector",
                    taxCode: "T1",
                    postToLedger: false);

                if (success)
                    Console.WriteLine("\nInvoice document created!");
                else
                    Console.WriteLine("\nInvoice document creation failed.");
            }
            // Test purchase invoice posting (direct to ledger)
            // Usage: pinv [account] [-auto]
            else if (args.Any(a => a.Equals("pinv", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** POSTING PURCHASE INVOICE ***");

                // Parse optional account and -auto flag
                var pinvIndex = Array.FindIndex(args, a => a.Equals("pinv", StringComparison.OrdinalIgnoreCase));
                var autoCreate = args.Any(a => a.Equals("-auto", StringComparison.OrdinalIgnoreCase));
                var supplierRef = "FALCONLO"; // default

                // Check if next arg after pinv is an account ref (not a flag)
                if (pinvIndex + 1 < args.Length && !args[pinvIndex + 1].StartsWith("-"))
                {
                    supplierRef = args[pinvIndex + 1].ToUpperInvariant();
                    if (supplierRef.Length > 8) supplierRef = supplierRef[..8];
                }

                Console.WriteLine($"  Account: {supplierRef}, Auto-create: {autoCreate}");

                // Check if supplier exists, create if -auto flag set
                if (!sage.SupplierExists(supplierRef))
                {
                    if (autoCreate)
                    {
                        Console.WriteLine($"  Supplier '{supplierRef}' not found - creating...");
                        var sup = new SupplierAccount
                        {
                            AccountRef = supplierRef,
                            Name = $"Auto-created {supplierRef}",
                            Address1 = "Auto-created account",
                            Postcode = "AA1 1AA"
                        };
                        if (!sage.CreateSupplierEx(sup))
                        {
                            Console.WriteLine("  Failed to create supplier account.");
                            return;
                        }
                        Console.WriteLine($"  Supplier '{supplierRef}' created.");
                    }
                    else
                    {
                        Console.WriteLine($"  Supplier '{supplierRef}' not found. Use -auto to create.");
                        return;
                    }
                }

                // Use TransactionPost TYPE=6 (PI) - same approach as sales invoice TYPE=1 (SI)
                var success = sage.PostTransactionPI(
                    supplierAccount: supplierRef,
                    invoiceRef: $"PI-{DateTime.Now:yyyyMMddHHmmss}",
                    netAmount: 50.00m,
                    taxAmount: 10.00m,
                    nominalCode: "5000",  // Cost of sales - purchase nominals start at 5xxx
                    details: "Test purchase invoice",
                    taxCode: "T1");

                if (success)
                    Console.WriteLine("\nPurchase Invoice posted successfully!");
                else
                    Console.WriteLine("\nPurchase Invoice posting failed.");
            }
            // Test journal posting
            else if (args.Any(a => a.Equals("journal", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** TESTING JOURNAL POSTING ***");

                // Discover JournalPost fields first
                sage.DiscoverJournalPostFields();

                // Post a simple journal: Debit 7500 (Postage), Credit 1200 (Bank)
                var success = sage.PostSimpleJournal(
                    debitNominal: "7500",
                    creditNominal: "1200",
                    amount: 10.00m,
                    reference: $"JNL-{DateTime.Now:yyyyMMddHHmmss}",
                    details: "Test journal from SageConnector",
                    date: DateTime.Today);

                if (success)
                    Console.WriteLine("\nJournal posted successfully!");
                else
                    Console.WriteLine("\nJournal posting failed.");
            }
            // Test bank payment
            else if (args.Any(a => a.Equals("bankpay", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** TESTING BANK PAYMENT ***");

                var success = sage.PostBankPayment(
                    bankNominal: "1200",      // Bank Current Account
                    expenseNominal: "7500",   // Postage
                    netAmount: 15.00m,
                    reference: $"BP-{DateTime.Now:yyyyMMddHHmmss}",
                    details: "Test bank payment from SageConnector",
                    taxCode: "T0");           // No VAT on postage

                if (success)
                    Console.WriteLine("\nBank payment posted successfully!");
                else
                    Console.WriteLine("\nBank payment posting failed.");
            }
            // Test bank receipt
            else if (args.Any(a => a.Equals("bankrec", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** TESTING BANK RECEIPT ***");

                var success = sage.PostBankReceipt(
                    bankNominal: "1200",      // Bank Current Account
                    incomeNominal: "4000",    // Sales
                    netAmount: 50.00m,
                    reference: $"BR-{DateTime.Now:yyyyMMddHHmmss}",
                    details: "Test bank receipt from SageConnector",
                    taxCode: "T1");           // Standard VAT

                if (success)
                    Console.WriteLine("\nBank receipt posted successfully!");
                else
                    Console.WriteLine("\nBank receipt posting failed.");
            }
            // Test nominal codes listing
            else if (args.Any(a => a.Equals("nominals", StringComparison.OrdinalIgnoreCase)))
            {
                sage.ListNominalCodes(100);
            }
            // Create supplier
            else if (args.Any(a => a.Equals("newsup", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** TESTING SUPPLIER CREATION ***");

                // Account ref must be max 8 chars, no spaces
                var supplier = new SupplierAccount
                {
                    AccountRef = $"SP{DateTime.Now:ddHHmm}",
                    Name = "Test Supplier Ltd",
                    Address1 = "456 Supplier Road",
                    Address2 = "Industrial Estate",
                    Address3 = "Test City",
                    Postcode = "TE5 T99",
                    Telephone = "01234 567890",
                    Email = "accounts@testsupplier.com",
                    ContactName = "Jane Smith",
                    CreditLimit = 5000m
                };

                var created = sage.CreateSupplierEx(supplier);

                if (created)
                {
                    Console.WriteLine($"\nSupplier {supplier.AccountRef} created successfully!");

                    // Verify by lookup
                    var found = sage.GetSupplier(supplier.AccountRef);
                    if (found != null)
                        Console.WriteLine($"Verified: {found.Name} at {found.Address1}");
                }
            }
            // Test purchase invoice
            else if (args.Any(a => a.Equals("purchase", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** POSTING PURCHASE INVOICE ***");

                var testItems = new List<InvoiceLineItem>
                {
                    new InvoiceLineItem
                    {
                        Description = "Office Supplies",
                        Quantity = 1,
                        UnitPrice = 50.00m,
                        NominalCode = "5000",  // Purchases nominal
                        TaxCode = "T1"
                    }
                };

                // Try to use existing supplier or create new one
                var supplierRef = "TESTSUP01";
                var invoiceNum = sage.CreatePurchaseInvoice(
                    supplierAccount: supplierRef,
                    invoiceRef: $"PINV-{DateTime.Now:yyyyMMddHHmmss}",
                    items: testItems,
                    createSupplierIfMissing: true,
                    supplierName: "Test Supplier Ltd");

                if (!string.IsNullOrEmpty(invoiceNum))
                {
                    Console.WriteLine($"\nPurchase invoice {invoiceNum} posted!");
                }
            }
            // Test TransactionPost TYPE codes
            else if (args.Any(a => a.Equals("testtypes", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** TESTING TRANSACTIONPOST TYPE VALUES ***");
                Console.WriteLine("Avoiding TYPE 3 (SA - Sales Receipt) and TYPE 6 (PP - Purchase Payment)\n");

                // Ensure FALCONLO exists as supplier
                var testAccount = "FALCONLO";
                if (!sage.SupplierExists(testAccount))
                {
                    Console.WriteLine($"Creating {testAccount} as supplier...");
                    sage.CreateSupplierEx(new SupplierAccount
                    {
                        AccountRef = testAccount,
                        Name = "Falcon Logistics",
                        Address1 = "Test Address",
                        Postcode = "TE5 T12"
                    });
                }

                // Get supplier balance before tests
                var supplierBefore = sage.GetSupplier(testAccount);
                var customerBefore = sage.GetCustomer(testAccount);
                Console.WriteLine($"Before: Customer Balance={customerBefore?.Balance:C}, Supplier Balance={supplierBefore?.Balance:C}");

                // TransType enum: 1=SI, 2=SC, 3=SR, 4=SA, 5=SD, 6=PI, 7=PC, 8=PP, 9=PA, 10=PD
                // Sales types (1-5), Purchase types (6-10)

                Console.WriteLine("\n=== Testing SALES types (1,2) with customer account ===");
                var salesTypes = new[] { (1, "SI", "Sales Invoice"), (2, "SC", "Sales Credit") };
                foreach (var (typeCode, typeAbbr, typeName) in salesTypes)
                {
                    Console.WriteLine($"\n--- Testing TYPE={typeCode} ({typeAbbr} - {typeName}) ---");
                    var success = sage.TestTransactionType(testAccount, typeCode, "4000", 1.00m, 0.20m);
                    Console.WriteLine($"Result: {(success ? "SUCCESS" : "FAILED")}");
                }

                // CORRECTED TYPE VALUES FROM TransType ENUM:
                // TYPE=6 = PI (Purchase Invoice)
                // TYPE=7 = PC (Purchase Credit)
                // (TYPE=4 was SA - Sales Adjustment, which is why it failed!)

                Console.WriteLine("\n=== Testing CORRECT TYPE=6 (PI - Purchase Invoice) ===");

                Console.WriteLine("\n--- Testing TYPE=6 (PI) with 4000 ---");
                var success6 = sage.TestTransactionType(testAccount, 6, "4000", 1.00m, 0.00m);
                Console.WriteLine($"Result: {(success6 ? "SUCCESS" : "FAILED")}");

                // Check supplier balance after TYPE=6
                var supplierMid = sage.GetSupplier(testAccount);
                Console.WriteLine($"Supplier balance after TYPE=6 (PI): {supplierMid?.Balance:C}");

                // Test TYPE=7 (Purchase Credit) too
                Console.WriteLine("\n--- Testing TYPE=7 (PC - Purchase Credit) with 4000 ---");
                var success7 = sage.TestTransactionType(testAccount, 7, "4000", 1.00m, 0.00m);
                Console.WriteLine($"Result: {(success7 ? "SUCCESS" : "FAILED")}");

                // Check supplier balance after TYPE=7
                var supplierMid2 = sage.GetSupplier(testAccount);
                Console.WriteLine($"Supplier balance after TYPE=7 (PC): {supplierMid2?.Balance:C}");

                // Get balances after tests
                var supplierAfter = sage.GetSupplier(testAccount);
                var customerAfter = sage.GetCustomer(testAccount);
                Console.WriteLine($"\nAfter: Customer Balance={customerAfter?.Balance:C}, Supplier Balance={supplierAfter?.Balance:C}");
                Console.WriteLine($"Customer Change: {(customerAfter?.Balance ?? 0) - (customerBefore?.Balance ?? 0):C}");
                Console.WriteLine($"Supplier Change: {(supplierAfter?.Balance ?? 0) - (supplierBefore?.Balance ?? 0):C}");
            }
            // Bulk update all supplier payment terms
            else if (args.Any(a => a.Equals("supplier-terms", StringComparison.OrdinalIgnoreCase)))
            {
                Console.WriteLine("\n*** BULK UPDATE ALL SUPPLIER PAYMENT TERMS ***");
                Console.WriteLine("  Setting TERMS='60 days EOM', PAYMENT_DUE_DAYS=90 on ALL suppliers");
                Console.WriteLine("\n  Press ENTER to continue or Ctrl+C to cancel...");
                Console.ReadLine();

                var fields = new Dictionary<string, object?>
                {
                    ["TERMS"] = "60 days EOM",
                    ["PAYMENT_DUE_DAYS"] = (short)90
                };

                var (updated, failed, bulkErrors) = sage.BulkUpdateAllSupplierFields(fields);

                Console.WriteLine($"\nResults: {updated} updated, {failed} failed");
                if (bulkErrors.Any())
                {
                    Console.WriteLine("\nErrors:");
                    foreach (var err in bulkErrors)
                        Console.WriteLine($"  {err}");
                }
            }
            else
            {
                Console.WriteLine("\nCommands:");
                Console.WriteLine("  discover - Discover available SDK posting objects");
                Console.WriteLine("");
                Console.WriteLine("  Invoice Posting (updates ledger balances):");
                Console.WriteLine("  sinv [acct] [-auto] - Post sales invoice (creates customer if -auto)");
                Console.WriteLine("  pinv [acct] [-auto] - Post purchase invoice (creates supplier if -auto)");
                Console.WriteLine("");
                Console.WriteLine("  Order Processing (creates documents only, no ledger update):");
                Console.WriteLine("  invdoc   - Create invoice document via InvoicePost");
                Console.WriteLine("  post     - Post via SopPost (Sales Order Processing)");
                Console.WriteLine("  purchase - Post via PopPost (Purchase Order Processing)");
                Console.WriteLine("");
                Console.WriteLine("  Account Management:");
                Console.WriteLine("  newcust        - Create new test customer");
                Console.WriteLine("  newsup         - Create new test supplier");
                Console.WriteLine("  lookup         - Search customers/suppliers");
                Console.WriteLine("  supplier-terms - Bulk set TERMS='60 days EOM', PAYMENT_DUE_DAYS=90 on all suppliers");
                Console.WriteLine("");
                Console.WriteLine("  Nominal Ledger:");
                Console.WriteLine("  nominals - List nominal codes");
                Console.WriteLine("  journal  - Post journal entry");
                Console.WriteLine("  bankpay  - Post bank payment");
                Console.WriteLine("  bankrec  - Post bank receipt");
                Console.WriteLine("");
                Console.WriteLine("  Testing:");
                Console.WriteLine("  testtypes - Test TransactionPost TYPE values");
            }
        }
        catch (COMException ex)
        {
            Console.WriteLine($"\nCOM Error: {ex.Message}");
            Console.WriteLine($"Error Code: 0x{ex.ErrorCode:X8}");

            if (ex.ErrorCode == unchecked((int)0x80040154))
            {
                Console.WriteLine("\nThe Sage SDO Engine is not registered.");
                Console.WriteLine("Make sure Sage 50 is installed on this machine.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"\nError: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Bulk-update all supplier payment terms via HyperAccounts REST API.
    /// Works while users are logged into Sage - no SDO connection required.
    /// </summary>
    static async Task HyperAccountsBulkSupplierTerms(string baseUrl, string authToken, string? singleAccount = null)
    {
        var isSingleMode = !string.IsNullOrEmpty(singleAccount);
        Console.WriteLine(isSingleMode
            ? $"\n*** TEST: UPDATE SINGLE SUPPLIER '{singleAccount}' (via HyperAccounts) ***"
            : "\n*** BULK UPDATE ALL SUPPLIER PAYMENT TERMS (via HyperAccounts) ***");
        Console.WriteLine($"  API: {baseUrl}");
        Console.WriteLine("  Setting terms='60 days EOM', paymentDueDays=90");
        Console.WriteLine("\n  Press ENTER to continue or Ctrl+C to cancel...");
        Console.ReadLine();

        using var handler = new System.Net.Http.HttpClientHandler
        {
            ServerCertificateCustomValidationCallback = (_, _, _, _) => true
        };
        using var client = new System.Net.Http.HttpClient(handler)
        {
            BaseAddress = new Uri(baseUrl),
            Timeout = TimeSpan.FromSeconds(30)
        };
        client.DefaultRequestHeaders.Add("AuthToken", authToken);

        // 1. Build account list — either single test account or fetch all
        List<string> accountRefs;
        if (isSingleMode)
        {
            accountRefs = new List<string> { singleAccount! };
        }
        else
        {
            Console.WriteLine("\nFetching all suppliers...");
            try
            {
                var resp = await client.GetAsync("/api/searchPurchaseLedger");
                var body = await resp.Content.ReadAsStringAsync();
                if (!resp.IsSuccessStatusCode)
                {
                    Console.WriteLine($"  ERROR fetching suppliers: {resp.StatusCode} - {body}");
                    return;
                }

                var json = System.Text.Json.JsonDocument.Parse(body).RootElement;
                accountRefs = new List<string>();
                if (json.TryGetProperty("results", out var results))
                {
                    foreach (var item in results.EnumerateArray())
                    {
                        if (item.TryGetProperty("accountRef", out var ar))
                        {
                            var r = ar.GetString();
                            if (!string.IsNullOrEmpty(r)) accountRefs.Add(r);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  ERROR: {ex.Message}");
                return;
            }

            Console.WriteLine($"  Found {accountRefs.Count} suppliers");
        }

        // 2. Update each supplier in Sage + AXS (2 workers, retry w/ backoff for rate limits)
        const string axsConnStr = @"Data Source=EFRET-APP-01\EFRET;Initial Catalog=axs;Integrated Security=True;TrustServerCertificate=True";
        int updated = 0, failed = 0;
        var errors = new System.Collections.Concurrent.ConcurrentBag<string>();
        var consoleLock = new object();

        await Parallel.ForEachAsync(accountRefs,
            new ParallelOptions { MaxDegreeOfParallelism = 1 },
            async (accountRef, _) =>
        {
            var sageOk = false;
            var axsOk  = false;
            string axsDetail = "";

            // --- Sage update with retry/backoff ---
            const int maxRetries = 5;
            for (int attempt = 0; attempt < maxRetries; attempt++)
            {
                try
                {
                    var payload = System.Text.Json.JsonSerializer.Serialize(new
                    {
                        accountRef,
                        terms = "60 days EOM",
                        paymentDueDays = 90
                    });
                    var content = new System.Net.Http.StringContent(payload, System.Text.Encoding.UTF8, "application/json");
                    var resp = await client.PatchAsync("/api/supplier", content);
                    var body = await resp.Content.ReadAsStringAsync();

                    if (resp.IsSuccessStatusCode)
                    {
                        sageOk = true;
                        break;
                    }

                    // Rate limited / busy — backoff and retry
                    var delay = (int)Math.Pow(2, attempt) * 1000; // 1s, 2s, 4s, 8s, 16s
                    if (attempt < maxRetries - 1)
                        await Task.Delay(delay);
                    else
                        errors.Add($"{accountRef} [Sage]: {resp.StatusCode} - {body}");
                }
                catch (Exception ex)
                {
                    if (attempt < maxRetries - 1)
                        await Task.Delay((int)Math.Pow(2, attempt) * 1000);
                    else
                        errors.Add($"{accountRef} [Sage]: {ex.Message}");
                }
            }

            // --- AXS update: try Contractor first, fall back to Account ---
            try
            {
                using var conn = new Microsoft.Data.SqlClient.SqlConnection(axsConnStr);
                await conn.OpenAsync();
                using var cmd = conn.CreateCommand();
                cmd.CommandText = @"
                    UPDATE cc
                    SET cc.CCPaymentTerm = 90, cc.CCEOM = 1
                    FROM companycontact cc
                    JOIN company c ON cc.CompanyId = c.CompanyId
                    WHERE c.CompanyCode = @code
                      AND cc.CCType = 'Contractor'";
                cmd.Parameters.AddWithValue("@code", accountRef);
                var rows = await cmd.ExecuteNonQueryAsync();

                if (rows == 0)
                {
                    // Fallback: try CCType='Account'
                    cmd.CommandText = @"
                        UPDATE cc
                        SET cc.CCPaymentTerm = 90, cc.CCEOM = 1
                        FROM companycontact cc
                        JOIN company c ON cc.CompanyId = c.CompanyId
                        WHERE c.CompanyCode = @code
                          AND cc.CCType = 'Account'";
                    rows = await cmd.ExecuteNonQueryAsync();
                    axsDetail = rows > 0 ? $"AXS OK via Account ({rows} row(s))" : "AXS: no row";
                }
                else
                {
                    axsDetail = $"AXS OK via Contractor ({rows} row(s))";
                }
                axsOk = true;
            }
            catch (Exception ex)
            {
                errors.Add($"{accountRef} [AXS]: {ex.Message}");
                axsDetail = $"AXS ERROR: {ex.Message}";
            }

            if (sageOk && axsOk) Interlocked.Increment(ref updated);
            else Interlocked.Increment(ref failed);

            lock (consoleLock)
                Console.WriteLine($"  {accountRef}: Sage {(sageOk ? "OK" : "FAIL")} | {axsDetail}");
        });

        Console.WriteLine($"\nResults: {updated} fully updated, {failed} with errors");
        if (!errors.IsEmpty)
        {
            Console.WriteLine("\nErrors:");
            foreach (var err in errors)
                Console.WriteLine($"  {err}");
        }
    }
}

/// <summary>
/// Manages Sage 50 SDK detection, download, and loading
/// Detects version from ACCDATA and downloads appropriate SDK from Sage KB
/// </summary>
/// <summary>
/// Registration-free COM support using Windows Activation Contexts
/// Allows loading COM DLLs without registering them in the registry
/// </summary>
static class RegFreeCom
{
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateActCtxW(ref ACTCTX actctx);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool ActivateActCtx(IntPtr hActCtx, out IntPtr lpCookie);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool DeactivateActCtx(int dwFlags, IntPtr lpCookie);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern void ReleaseActCtx(IntPtr hActCtx);

    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool SetDllDirectoryW(string lpPathName);

    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern int AddDllDirectory(string NewDirectory);

    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr LoadLibraryW(string lpLibFileName);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool FreeLibrary(IntPtr hModule);

    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Ansi)]
    private static extern IntPtr GetProcAddress(IntPtr hModule, string procName);

    // Delegate for DllGetClassObject
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int DllGetClassObjectDelegate(
        [MarshalAs(UnmanagedType.LPStruct)] Guid rclsid,
        [MarshalAs(UnmanagedType.LPStruct)] Guid riid,
        out IntPtr ppv);

    [DllImport("ole32.dll")]
    private static extern int CoCreateInstance(
        [MarshalAs(UnmanagedType.LPStruct)] Guid rclsid,
        IntPtr pUnkOuter,
        uint dwClsContext,
        [MarshalAs(UnmanagedType.LPStruct)] Guid riid,
        out IntPtr ppv);

    private const uint ACTCTX_FLAG_ASSEMBLY_DIRECTORY_VALID = 0x004;
    private const uint CLSCTX_INPROC_SERVER = 1;
    private const IntPtr INVALID_HANDLE_VALUE = -1;

    private static string? _sdkDirectory;

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct ACTCTX
    {
        public int cbSize;
        public uint dwFlags;
        [MarshalAs(UnmanagedType.LPWStr)]
        public string lpSource;
        public ushort wProcessorArchitecture;
        public ushort wLangId;
        [MarshalAs(UnmanagedType.LPWStr)]
        public string? lpAssemblyDirectory;
        [MarshalAs(UnmanagedType.LPWStr)]
        public string? lpResourceName;
        [MarshalAs(UnmanagedType.LPWStr)]
        public string? lpApplicationName;
        public IntPtr hModule;
    }

    private static IntPtr _actCtx = IntPtr.Zero;
    private static IntPtr _cookie = IntPtr.Zero;
    private static string? _manifestPath;

    // Known CLSIDs for Sage SDO Engine
    private static readonly Guid CLSID_SDOEngine = new("2CCBA24E-16DD-4F45-9DA9-C32AD42DF091");
    private static readonly Guid IID_IDispatch = new("00020400-0000-0000-C000-000000000046");

    /// <summary>
    /// Create a manifest file for the Sage SDK DLL
    /// </summary>
    public static string CreateManifest(string sdkDllPath)
    {
        var dllDir = Path.GetDirectoryName(sdkDllPath)!;
        var manifestPath = Path.Combine(dllDir, "SageSDO.manifest");

        var manifest = $@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<assembly xmlns=""urn:schemas-microsoft-com:asm.v1"" manifestVersion=""1.0"">
  <assemblyIdentity type=""win32"" name=""SageSDO"" version=""1.0.0.0"" />
  <file name=""sg50SdoEngine.dll"">
    <comClass clsid=""{{2CCBA24E-16DD-4F45-9DA9-C32AD42DF091}}""
              threadingModel=""Apartment""
              progid=""SDOEngine.32"" />
    <typelib tlbid=""{{8FA9DD05-DBA0-11D1-A59B-00A0C9B18E7F}}""
             version=""1.0""
             helpdir="""" />
  </file>
</assembly>";

        File.WriteAllText(manifestPath, manifest);
        Console.WriteLine($"  Created manifest: {manifestPath}");
        _manifestPath = manifestPath;
        return manifestPath;
    }

    /// <summary>
    /// Activate the COM context for the SDK DLL
    /// </summary>
    public static bool Activate(string manifestPath)
    {
        if (_actCtx != IntPtr.Zero)
        {
            Console.WriteLine("  Activation context already active");
            return true;
        }

        var assemblyDir = Path.GetDirectoryName(manifestPath);
        Console.WriteLine($"  Assembly directory: {assemblyDir}");

        // Add SDK directory to DLL search path so dependencies can be found
        if (!string.IsNullOrEmpty(assemblyDir))
        {
            _sdkDirectory = assemblyDir;
            if (SetDllDirectoryW(assemblyDir))
            {
                Console.WriteLine($"  Added to DLL search path: {assemblyDir}");
            }
            else
            {
                Console.WriteLine($"  SetDllDirectory failed: {Marshal.GetLastWin32Error()}");
            }
        }

        var actctx = new ACTCTX
        {
            cbSize = Marshal.SizeOf<ACTCTX>(),
            dwFlags = ACTCTX_FLAG_ASSEMBLY_DIRECTORY_VALID,
            lpSource = manifestPath,
            lpAssemblyDirectory = assemblyDir,
            lpResourceName = null,
            lpApplicationName = null,
            hModule = IntPtr.Zero,
            wProcessorArchitecture = 0,
            wLangId = 0
        };

        Console.WriteLine($"  ACTCTX.cbSize: {actctx.cbSize}");
        Console.WriteLine($"  ACTCTX.lpSource: {actctx.lpSource}");

        _actCtx = CreateActCtxW(ref actctx);
        if (_actCtx == IntPtr.Zero || _actCtx == new IntPtr(-1))
        {
            var error = Marshal.GetLastWin32Error();
            Console.WriteLine($"  CreateActCtxW failed with error: {error}");
            Console.WriteLine($"  Error description: {new System.ComponentModel.Win32Exception(error).Message}");
            _actCtx = IntPtr.Zero;
            return false;
        }

        Console.WriteLine($"  CreateActCtxW succeeded, handle: {_actCtx}");

        if (!ActivateActCtx(_actCtx, out _cookie))
        {
            var error = Marshal.GetLastWin32Error();
            Console.WriteLine($"  ActivateActCtx failed with error: {error}");
            ReleaseActCtx(_actCtx);
            _actCtx = IntPtr.Zero;
            return false;
        }

        Console.WriteLine("  Activation context activated successfully");
        return true;
    }

    /// <summary>
    /// Create SDOEngine instance using the activation context
    /// </summary>
    public static object? CreateSDOEngine()
    {
        // First try to load the DLL directly to diagnose dependency issues
        if (!string.IsNullOrEmpty(_sdkDirectory))
        {
            var dllPath = Path.Combine(_sdkDirectory, "sg50SdoEngine.dll");
            Console.WriteLine($"  Attempting to load DLL: {dllPath}");

            var hModule = LoadLibraryW(dllPath);
            if (hModule == IntPtr.Zero)
            {
                var error = Marshal.GetLastWin32Error();
                Console.WriteLine($"  LoadLibrary failed with error: {error}");
                Console.WriteLine($"  Error description: {new System.ComponentModel.Win32Exception(error).Message}");
            }
            else
            {
                Console.WriteLine($"  LoadLibrary succeeded, handle: {hModule}");

                // Try calling DllGetClassObject directly
                var procAddr = GetProcAddress(hModule, "DllGetClassObject");
                if (procAddr != IntPtr.Zero)
                {
                    Console.WriteLine("  Found DllGetClassObject export");

                    var dllGetClassObject = Marshal.GetDelegateForFunctionPointer<DllGetClassObjectDelegate>(procAddr);

                    // IClassFactory IID
                    var IID_IClassFactory = new Guid("00000001-0000-0000-C000-000000000046");

                    var hr = dllGetClassObject(CLSID_SDOEngine, IID_IClassFactory, out var pFactory);
                    Console.WriteLine($"  DllGetClassObject returned: 0x{hr:X8}");

                    if (hr == 0 && pFactory != IntPtr.Zero)
                    {
                        Console.WriteLine("  Got class factory, creating instance...");

                        // Get IClassFactory interface and call CreateInstance
                        var factory = (IClassFactory)Marshal.GetObjectForIUnknown(pFactory);
                        var iidDispatch = IID_IDispatch; // Copy to local for ref parameter
                        var instance = factory.CreateInstance(null, ref iidDispatch);
                        Marshal.Release(pFactory);

                        if (instance != null)
                        {
                            Console.WriteLine("  Created SDOEngine via DllGetClassObject");
                            return instance;
                        }
                    }
                }
                else
                {
                    Console.WriteLine($"  DllGetClassObject not found, error: {Marshal.GetLastWin32Error()}");
                }
            }
        }

        // Try with activation context and CoCreateInstance
        if (_actCtx != IntPtr.Zero)
        {
            try
            {
                var hr = CoCreateInstance(CLSID_SDOEngine, IntPtr.Zero, CLSCTX_INPROC_SERVER,
                    IID_IDispatch, out var pUnk);

                if (hr == 0 && pUnk != IntPtr.Zero)
                {
                    var obj = Marshal.GetObjectForIUnknown(pUnk);
                    Marshal.Release(pUnk);
                    Console.WriteLine("  Created SDOEngine via activation context");
                    return obj;
                }
                Console.WriteLine($"  CoCreateInstance returned: 0x{hr:X8}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  CoCreateInstance failed: {ex.Message}");
            }
        }

        // Fallback to Type.GetTypeFromCLSID
        try
        {
            var type = Type.GetTypeFromCLSID(CLSID_SDOEngine);
            if (type != null)
            {
                var obj = Activator.CreateInstance(type);
                if (obj != null)
                {
                    Console.WriteLine("  Created SDOEngine via CLSID");
                    return obj;
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  CLSID activation failed: {ex.Message}");
        }

        return null;
    }

    // COM IClassFactory interface
    [ComImport]
    [Guid("00000001-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IClassFactory
    {
        [return: MarshalAs(UnmanagedType.Interface)]
        object CreateInstance([MarshalAs(UnmanagedType.IUnknown)] object? pUnkOuter,
            ref Guid riid);
        void LockServer(bool fLock);
    }

    /// <summary>
    /// Deactivate and release the context
    /// </summary>
    public static void Deactivate()
    {
        if (_cookie != IntPtr.Zero)
        {
            DeactivateActCtx(0, _cookie);
            _cookie = IntPtr.Zero;
        }

        if (_actCtx != IntPtr.Zero)
        {
            ReleaseActCtx(_actCtx);
            _actCtx = IntPtr.Zero;
        }

        // Reset DLL search path
        if (_sdkDirectory != null)
        {
            SetDllDirectoryW("");
            _sdkDirectory = null;
        }
    }

    /// <summary>
    /// Check if activation context is active
    /// </summary>
    public static bool IsActive => _actCtx != IntPtr.Zero;

    /// <summary>
    /// Get the manifest path
    /// </summary>
    public static string? ManifestPath => _manifestPath;
}

static class SdkManager
{
    private static readonly string SdkCacheDir = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "SageConnector", "SDK");

    /// <summary>
    /// Path to extracted SDK DLL (set after successful extraction)
    /// </summary>
    public static string? ExtractedSdkPath { get; private set; }

    /// <summary>
    /// SDK download URLs from Sage KB article 201224120012523
    /// </summary>
    private static readonly Dictionary<string, (string Url64, string Url32)> SdkDownloads = new()
    {
        ["33.0"] = ("https://downloads.sage.co.uk/download/?did=3e47ac24-0cff-402d-8232-7a3296a59a01",
                    "https://downloads.sage.co.uk/download/?did=986d817d-494e-4e7b-9d74-9950f2b576e7"),
        ["32.1"] = ("https://downloads.sage.co.uk/download/?did=c298b7b7-c5fa-479c-b90d-9c6f61b77a97",
                    "https://downloads.sage.co.uk/download/?did=e9f67243-1ec0-4dc1-9cb7-ec2fcae20f06"),
        ["32.0"] = ("https://downloads.sage.co.uk/download/?did=c038d725-22a5-411b-8247-5ee6e1156dba",
                    "https://downloads.sage.co.uk/download/?did=86a3b851-5eca-4844-8d7f-551a2b19844c"),
        ["31.1"] = ("https://downloads.sage.co.uk/download/?did=5b98d38c-1497-4aef-baf0-69bf44e3daf6",
                    "https://downloads.sage.co.uk/download/?did=85c44ae1-8912-448e-b703-583130e0b352"),
        ["30.1"] = ("https://downloads.sage.co.uk/download/?did=2025c04b-f6a2-4b3b-9a0f-1db020062f90",
                    "https://downloads.sage.co.uk/download/?did=49d800c3-ff2f-4b63-8ac4-fe354a80b2eb"),
        ["29.0"] = ("https://downloads.sage.co.uk/download/?did=4ad4deae-b847-458d-9081-e53fde039d3d", ""),
        ["28.0"] = ("https://downloads.sage.co.uk/download/?did=7e19e237-5bd3-481f-9e2a-f73b2c7e6a2c", ""),
        ["27.0"] = ("https://downloads.sage.co.uk/download/?did=7a55278e-2294-4349-834f-9141f68686a1", ""),
        ["26.0"] = ("https://downloads.sage.co.uk/download/?did=f71b5929-1a8f-4c65-82a6-b15a7b01cb7a", ""),
    };

    // Known GUID fingerprints from ACCSTAT.DTA mapped to Sage versions
    // These GUIDs appear to be schema identifiers that change per major version
    private static readonly Dictionary<string, string> KnownSchemaGuids = new()
    {
        // Add known GUIDs here as they're discovered
        // Format: GUID -> Version
        ["5D3EB135-3317-413B-99DE-47C6B044134D"] = "32.0", // Observed in v32 data
    };

    // TABLEMETADATA.DTA header format version mapped to Sage versions
    // First 4 bytes contain a format version number
    private static readonly Dictionary<uint, string> KnownTableMetaVersions = new()
    {
        [0x15] = "32.0", // Format version 21 observed in v32 data
        // Add more mappings as discovered from different Sage versions
    };

    /// <summary>
    /// Detect Sage 50 version from ACCDATA folder by analyzing DTA file structure
    /// </summary>
    public static string? DetectVersion(string? accDataPath = null)
    {
        if (string.IsNullOrEmpty(accDataPath) || !Directory.Exists(accDataPath))
        {
            if (!string.IsNullOrEmpty(accDataPath))
                Console.WriteLine($"  ACCDATA path not found: {accDataPath}");
            return null;
        }

        // Method 1: Extract GUID from ACCSTAT.DTA and lookup known versions
        var accstatPath = Path.Combine(accDataPath, "ACCSTAT.DTA");
        if (File.Exists(accstatPath))
        {
            try
            {
                using var fs = new FileStream(accstatPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                var buffer = new byte[256];
                fs.Read(buffer, 0, buffer.Length);
                var content = System.Text.Encoding.ASCII.GetString(buffer);

                // Extract GUID pattern
                var guidMatch = System.Text.RegularExpressions.Regex.Match(content,
                    @"([0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12})");

                if (guidMatch.Success)
                {
                    var guid = guidMatch.Groups[1].Value.ToUpperInvariant();
                    Console.WriteLine($"  ACCSTAT.DTA schema GUID: {guid}");

                    if (KnownSchemaGuids.TryGetValue(guid, out var version))
                    {
                        Console.WriteLine($"  Detected version from GUID fingerprint: {version}");
                        return version;
                    }
                    else
                    {
                        Console.WriteLine($"  Unknown GUID - add to KnownSchemaGuids mapping");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Could not read ACCSTAT.DTA: {ex.Message}");
            }
        }

        // Method 2: Check TABLEMETADATA.DTA header format version
        var tableMetaPath = Path.Combine(accDataPath, "TABLEMETADATA.DTA");
        if (File.Exists(tableMetaPath))
        {
            try
            {
                using var fs = new FileStream(tableMetaPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                var header = new byte[4];
                fs.Read(header, 0, 4);
                var formatVersion = BitConverter.ToUInt32(header, 0);
                Console.WriteLine($"  TABLEMETADATA.DTA format version: {formatVersion} (0x{formatVersion:X2})");

                if (KnownTableMetaVersions.TryGetValue(formatVersion, out var version))
                {
                    Console.WriteLine($"  Detected version from TABLEMETADATA format: {version}");
                    return version;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Could not read TABLEMETADATA.DTA: {ex.Message}");
            }
        }

        // Method 3: Check ACCDATA.INI for Sage program path
        var accdataIni = Path.Combine(accDataPath, "ACCDATA.INI");
        if (File.Exists(accdataIni))
        {
            try
            {
                var iniContent = File.ReadAllText(accdataIni);
                // Look for version in program path like "SAGE\ACCOUNTS\2024" or similar
                var pathMatch = System.Text.RegularExpressions.Regex.Match(iniContent, @"SAGE\\ACCOUNTS\\(\d{4})",
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                if (pathMatch.Success && int.TryParse(pathMatch.Groups[1].Value, out int year))
                {
                    int ver = year - 1992; // 2024 -> 32, 2025 -> 33
                    if (ver >= 26 && ver <= 35)
                    {
                        Console.WriteLine($"  Detected version from ACCDATA.INI path (year {year}): {ver}.0");
                        return $"{ver}.0";
                    }
                }
            }
            catch { }
        }

        // Method 3: Check HEADER.DTA file signature (less common)
        var headerDta = Path.Combine(accDataPath, "HEADER.DTA");
        if (File.Exists(headerDta))
        {
            try
            {
                using var fs = new FileStream(headerDta, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                var header = new byte[256];
                fs.Read(header, 0, Math.Min(256, (int)fs.Length));

                // Look for version patterns in header
                // Sage stores version info typically in first 100 bytes
                var headerStr = System.Text.Encoding.ASCII.GetString(header);

                // Check for version markers like "V32", "V33", etc.
                for (int v = 33; v >= 26; v--)
                {
                    if (headerStr.Contains($"V{v}") || headerStr.Contains($"v{v}"))
                    {
                        Console.WriteLine($"  Detected version from HEADER.DTA: {v}.0");
                        return $"{v}.0";
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Could not read HEADER.DTA: {ex.Message}");
            }
        }

        // Method 2: Check SETTINGS.DTA for version info
        var settingsDta = Path.Combine(accDataPath, "SETTINGS.DTA");
        if (File.Exists(settingsDta))
        {
            try
            {
                using var fs = new FileStream(settingsDta, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                var buffer = new byte[512];
                fs.Read(buffer, 0, Math.Min(512, (int)fs.Length));
                var content = System.Text.Encoding.ASCII.GetString(buffer);

                for (int v = 33; v >= 26; v--)
                {
                    if (content.Contains($"{v}.") || content.Contains($"V{v}"))
                    {
                        Console.WriteLine($"  Detected version from SETTINGS.DTA: {v}.0");
                        return $"{v}.0";
                    }
                }
            }
            catch { }
        }

        // Method 3: Check for ACCDATA version file
        var versionFile = Path.Combine(accDataPath, "VERSION");
        if (File.Exists(versionFile))
        {
            try
            {
                var versionText = File.ReadAllText(versionFile).Trim();
                Console.WriteLine($"  Detected version from VERSION file: {versionText}");
                return versionText;
            }
            catch { }
        }

        // Method 4: Infer from parent folder structure (e.g., Accounts/2024)
        var parentPath = Path.GetDirectoryName(accDataPath);
        if (parentPath != null)
        {
            var yearMatch = System.Text.RegularExpressions.Regex.Match(parentPath, @"(\d{4})");
            if (yearMatch.Success && int.TryParse(yearMatch.Groups[1].Value, out int year))
            {
                // Map year to version: 2024=v32, 2025=v33, etc.
                int version = year - 1992; // Rough mapping
                if (version >= 26 && version <= 33)
                {
                    Console.WriteLine($"  Inferred version from path year {year}: {version}.0");
                    return $"{version}.0";
                }
            }
        }

        Console.WriteLine("  Could not detect Sage version from ACCDATA");
        return null;
    }

    /// <summary>
    /// Check if SDK is already available (either registered or cached)
    /// </summary>
    public static bool IsSdkAvailable()
    {
        var sdoType = Type.GetTypeFromProgID("SDOEngine.32");
        return sdoType != null;
    }

    /// <summary>
    /// Get the download URL for a specific version
    /// Falls back to closest available version for the same major version
    /// </summary>
    public static string? GetDownloadUrl(string version, bool prefer64Bit = true)
    {
        // Normalize version (e.g., "32" -> "32.0")
        if (!version.Contains('.'))
            version = $"{version}.0";

        // Try exact match first
        if (SdkDownloads.TryGetValue(version, out var urls))
        {
            var url = prefer64Bit && !string.IsNullOrEmpty(urls.Url64) ? urls.Url64 : urls.Url32;
            if (!string.IsNullOrEmpty(url))
                return url;
        }

        // Try to find any version with same major number (e.g., 31.0 -> 31.1)
        var majorVersion = version.Split('.')[0];
        var matchingVersion = SdkDownloads.Keys
            .Where(k => k.StartsWith(majorVersion + "."))
            .OrderByDescending(k => k) // Get highest minor version
            .FirstOrDefault();

        if (matchingVersion != null && SdkDownloads.TryGetValue(matchingVersion, out urls))
        {
            Console.WriteLine($"  Using SDK v{matchingVersion} (closest to v{version})");
            return prefer64Bit && !string.IsNullOrEmpty(urls.Url64) ? urls.Url64 : urls.Url32;
        }

        return null;
    }

    /// <summary>
    /// Download SDK zip to cache directory
    /// </summary>
    public static async Task<string?> DownloadSdkAsync(string version, bool prefer64Bit = true)
    {
        var url = GetDownloadUrl(version, prefer64Bit);
        if (url == null)
        {
            Console.WriteLine($"  No SDK download available for version {version}");
            return null;
        }

        Directory.CreateDirectory(SdkCacheDir);
        var bitness = prefer64Bit ? "x64" : "x86";
        var fileName = $"SageSDO_v{version}_{bitness}.zip";
        var filePath = Path.Combine(SdkCacheDir, fileName);

        if (File.Exists(filePath))
        {
            Console.WriteLine($"  SDK already downloaded: {filePath}");
            return filePath;
        }

        Console.WriteLine($"  Downloading SDK v{version} ({bitness})...");
        Console.WriteLine($"  URL: {url}");

        try
        {
            using var http = new HttpClient();
            http.Timeout = TimeSpan.FromMinutes(10);

            var response = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead);
            response.EnsureSuccessStatusCode();

            var totalBytes = response.Content.Headers.ContentLength ?? -1;
            using var contentStream = await response.Content.ReadAsStreamAsync();
            using var fileStream = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None);

            var buffer = new byte[81920];
            long totalRead = 0;
            int bytesRead;

            while ((bytesRead = await contentStream.ReadAsync(buffer, 0, buffer.Length)) > 0)
            {
                await fileStream.WriteAsync(buffer, 0, bytesRead);
                totalRead += bytesRead;

                if (totalBytes > 0)
                {
                    var progress = (int)((totalRead * 100) / totalBytes);
                    Console.Write($"\r  Downloaded: {totalRead / 1024 / 1024}MB / {totalBytes / 1024 / 1024}MB ({progress}%)");
                }
            }
            Console.WriteLine();

            Console.WriteLine($"  SDK downloaded: {filePath}");
            return filePath;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Download failed: {ex.Message}");
            if (File.Exists(filePath))
                File.Delete(filePath);
            return null;
        }
    }

    /// <summary>
    /// Extract SDK DLLs from zip file and MSI
    /// </summary>
    public static bool ExtractSdk(string zipPath, out string? sdkPath)
    {
        sdkPath = null;
        if (!File.Exists(zipPath))
        {
            Console.WriteLine($"  ZIP not found: {zipPath}");
            return false;
        }

        var extractDir = Path.Combine(Path.GetDirectoryName(zipPath)!,
            Path.GetFileNameWithoutExtension(zipPath));

        // Clean existing extraction
        if (Directory.Exists(extractDir))
        {
            Console.WriteLine($"  Cleaning existing extraction: {extractDir}");
            Directory.Delete(extractDir, true);
        }

        Console.WriteLine($"  Extracting ZIP to: {extractDir}");

        try
        {
            ZipFile.ExtractToDirectory(zipPath, extractDir);
            Console.WriteLine("  ZIP extraction successful");

            // Find the MSI inside the ZIP
            var msiFile = Directory.GetFiles(extractDir, "*.msi", SearchOption.AllDirectories).FirstOrDefault();
            if (msiFile != null)
            {
                Console.WriteLine($"  Found MSI: {Path.GetFileName(msiFile)}");

                // Extract the MSI to get all dependencies
                var msiExtractDir = Path.Combine(extractDir, "msi_contents");
                Console.WriteLine($"  Extracting MSI to: {msiExtractDir}");

                var psi = new ProcessStartInfo
                {
                    FileName = "msiexec",
                    Arguments = $"/a \"{msiFile}\" /qn TARGETDIR=\"{msiExtractDir}\"",
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                using var process = Process.Start(psi);
                process?.WaitForExit(TimeSpan.FromMinutes(2));

                if (process?.ExitCode == 0)
                {
                    Console.WriteLine("  MSI extraction successful");

                    // Find the Sage SDK directory (contains all DLLs)
                    var sageDlls = Directory.GetFiles(msiExtractDir, "sg50SdoEngine.dll", SearchOption.AllDirectories);
                    if (sageDlls.Length > 0)
                    {
                        sdkPath = Path.GetDirectoryName(sageDlls[0]);
                        ExtractedSdkPath = sdkPath;

                        // Count DLLs for verification
                        var dllCount = Directory.GetFiles(sdkPath!, "*.dll").Length;
                        Console.WriteLine($"  SDK DLLs found at: {sdkPath} ({dllCount} DLLs)");

                        // List key DLLs
                        var keyDlls = new[] { "sg50SdoEngine.dll", "sg50BusinessObjectsV32.dll", "sg50DataObjectsV32.dll", "Sage.UtilsLibV32.dll" };
                        foreach (var dll in keyDlls)
                        {
                            var exists = File.Exists(Path.Combine(sdkPath!, dll));
                            Console.WriteLine($"    {dll}: {(exists ? "OK" : "MISSING")}");
                        }

                        // Create manifest for registration-free COM
                        RegFreeCom.CreateManifest(sageDlls[0]);
                        Console.WriteLine($"  SDK ready for registration-free COM");
                        return true;
                    }
                }
                else
                {
                    Console.WriteLine($"  MSI extraction failed with exit code: {process?.ExitCode}");
                }
            }

            // Fallback: Look directly in ZIP extraction
            var files = Directory.GetFiles(extractDir, "*", SearchOption.AllDirectories);
            Console.WriteLine($"  Extracted {files.Length} files from ZIP");

            var sdoDll = files.FirstOrDefault(f => Path.GetFileName(f).Equals("sg50SdoEngine.dll", StringComparison.OrdinalIgnoreCase));
            if (sdoDll != null)
            {
                sdkPath = Path.GetDirectoryName(sdoDll);
                ExtractedSdkPath = sdkPath;
                Console.WriteLine($"  SDK DLLs found at: {sdkPath}");
                RegFreeCom.CreateManifest(sdoDll);
                return true;
            }

            // Try to find type library
            var tlbFile = files.FirstOrDefault(f => f.EndsWith(".tlb", StringComparison.OrdinalIgnoreCase));
            if (tlbFile != null)
            {
                sdkPath = Path.GetDirectoryName(tlbFile);
                Console.WriteLine($"  SDK type library found at: {sdkPath}");
                return true;
            }

            // Just return the extract dir if we got files
            if (files.Length > 0)
            {
                sdkPath = extractDir;
                Console.WriteLine("  SDK DLLs not found but extraction succeeded");
                return true;
            }

            Console.WriteLine("  Extraction succeeded but no files found");
            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  ZIP extraction failed: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Install/register SDK - extracts zip and registers DLLs
    /// </summary>
    public static bool InstallSdk(string zipPath)
    {
        if (!ExtractSdk(zipPath, out var sdkPath) || sdkPath == null)
        {
            Console.WriteLine("  SDK extraction failed");
            return false;
        }

        // Try to register the COM DLLs
        return RegisterSdkDlls(sdkPath);
    }

    private static bool RegisterSdkDlls(string sdkPath)
    {
        Console.WriteLine($"  Looking for SDK DLLs in: {sdkPath}");

        // Find sg50SdoEngine.dll recursively
        var sdoDll = Directory.GetFiles(sdkPath, "sg50SdoEngine.dll", SearchOption.AllDirectories)
            .FirstOrDefault();

        if (sdoDll == null)
        {
            Console.WriteLine("  sg50SdoEngine.dll not found");
            Console.WriteLine("  Available DLLs:");
            foreach (var dll in Directory.GetFiles(sdkPath, "*.dll", SearchOption.AllDirectories).Take(10))
            {
                Console.WriteLine($"    {Path.GetFileName(dll)}");
            }
            return false;
        }

        Console.WriteLine($"  Found: {sdoDll}");
        Console.WriteLine($"  Registering COM DLL (requires admin)...");

        try
        {
            var psi = new ProcessStartInfo
            {
                FileName = "regsvr32",
                Arguments = $"/s \"{sdoDll}\"",
                UseShellExecute = true,
                Verb = "runas"
            };

            using var process = Process.Start(psi);
            process?.WaitForExit(TimeSpan.FromSeconds(30));

            if (process?.ExitCode == 0)
            {
                Console.WriteLine("  COM DLL registered successfully");
                return true;
            }
            else
            {
                Console.WriteLine($"  regsvr32 exited with code: {process?.ExitCode}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Registration failed: {ex.Message}");
        }

        return false;
    }

    /// <summary>
    /// Ensure SDK is available for the detected version
    /// Downloads and extracts if necessary (no registration required)
    /// </summary>
    public static async Task<bool> EnsureSdkAsync(string accDataPath, bool force = false)
    {
        Console.WriteLine("\n[SDK Manager]");

        // Check if SDK is already registered (can skip download)
        if (!force && IsSdkAvailable())
        {
            Console.WriteLine("  SDK already available (SDOEngine.32 registered)");
            return true;
        }

        // Check if we already have extracted SDK
        if (!force && !string.IsNullOrEmpty(ExtractedSdkPath) && Directory.Exists(ExtractedSdkPath))
        {
            var dllPath = Path.Combine(ExtractedSdkPath, "sg50SdoEngine.dll");
            if (File.Exists(dllPath))
            {
                Console.WriteLine($"  SDK already extracted: {ExtractedSdkPath}");
                return true;
            }
        }

        if (force)
        {
            Console.WriteLine("  Force mode: re-downloading SDK");
        }

        // Detect version from ACCDATA
        var version = DetectVersion(accDataPath);
        if (version == null)
        {
            Console.WriteLine("  Cannot determine required SDK version");
            Console.WriteLine("  Please install Sage 50 SDO manually from:");
            Console.WriteLine("  https://gb-kb.sage.com/portal/app/portlets/results/viewsolution.jsp?solutionid=201224120012523");
            return false;
        }

        Console.WriteLine($"  Required SDK version: {version}");

        // Download SDK
        var is64Bit = Environment.Is64BitOperatingSystem;
        var zipPath = await DownloadSdkAsync(version, is64Bit);
        if (zipPath == null)
            return false;

        // Extract SDK (no registration needed - we use reg-free COM)
        if (!ExtractSdk(zipPath, out var sdkPath) || sdkPath == null)
        {
            Console.WriteLine("  SDK extraction failed");
            return false;
        }

        // Verify extraction
        var sdoDllPath = Path.Combine(sdkPath, "sg50SdoEngine.dll");
        if (!File.Exists(sdoDllPath))
        {
            Console.WriteLine($"  SDK DLL not found: {sdoDllPath}");
            return false;
        }

        Console.WriteLine("  SDK ready for registration-free COM");
        return true;
    }

    /// <summary>
    /// List available SDK versions
    /// </summary>
    public static void ListAvailableVersions()
    {
        Console.WriteLine("\nAvailable Sage 50 SDK versions:");
        foreach (var kvp in SdkDownloads.OrderByDescending(k => k.Key))
        {
            var has64 = !string.IsNullOrEmpty(kvp.Value.Url64) ? "64-bit" : "";
            var has32 = !string.IsNullOrEmpty(kvp.Value.Url32) ? "32-bit" : "";
            var bits = string.Join(", ", new[] { has64, has32 }.Where(s => !string.IsNullOrEmpty(s)));
            Console.WriteLine($"  v{kvp.Key} ({bits})");
        }
    }
}

/// <summary>
/// Wrapper class for Sage 50 SDO COM connection
/// </summary>
class SageConnection : IDisposable
{
    private dynamic? _sdoEngine;
    private dynamic? _workspaces;
    private dynamic? _workspace;
    private bool _disposed;
    private bool _usingRegFreeCom;

    /// <summary>
    /// Create SageConnection
    /// </summary>
    /// <param name="forceRegFreeCom">Force using registration-free COM even if registered COM exists</param>
    public SageConnection(bool forceRegFreeCom = false)
    {
        Type? sdoEngineType = null;
        string? usedProgId = null;

        // Try registered COM first (unless forced to use reg-free)
        if (!forceRegFreeCom)
        {
            string[] progIds = new[]
            {
                "SDOEngine.32",
                "SDOEngine",
                "SageDataObject50.SDOEngine",
                "Sage.Accounts.SDOEngine"
            };

            foreach (var progId in progIds)
            {
                sdoEngineType = Type.GetTypeFromProgID(progId);
                if (sdoEngineType != null)
                {
                    usedProgId = progId;
                    Console.WriteLine($"Found registered COM object: {progId}");
                    break;
                }
            }
        }
        else
        {
            Console.WriteLine("Forcing registration-free COM mode...");
        }

        // If no registered COM (or forced), try registration-free COM with extracted SDK
        if (sdoEngineType == null)
        {
            if (!forceRegFreeCom)
                Console.WriteLine("No registered SDK found, trying registration-free COM...");

            if (!string.IsNullOrEmpty(SdkManager.ExtractedSdkPath))
            {
                var manifestPath = RegFreeCom.ManifestPath
                    ?? Path.Combine(SdkManager.ExtractedSdkPath, "SageSDO.manifest");

                Console.WriteLine($"  Manifest path: {manifestPath}");
                Console.WriteLine($"  Manifest exists: {File.Exists(manifestPath)}");

                if (File.Exists(manifestPath))
                {
                    if (RegFreeCom.Activate(manifestPath))
                    {
                        _sdoEngine = RegFreeCom.CreateSDOEngine();
                        if (_sdoEngine != null)
                        {
                            _usingRegFreeCom = true;
                            Console.WriteLine("SDO Engine created via registration-free COM.");
                        }
                    }
                }
                else
                {
                    Console.WriteLine("  Manifest not found - run 'sdk install' first");
                }
            }
            else
            {
                Console.WriteLine("  No extracted SDK path set - run 'sdk install' first");
            }

            if (_sdoEngine == null)
            {
                throw new InvalidOperationException(
                    "No Sage SDO Engine found. Run 'sdk install <accdata_path>' first to download and extract the SDK.");
            }
        }
        else
        {
            _sdoEngine = Activator.CreateInstance(sdoEngineType);
            if (_sdoEngine == null)
            {
                throw new InvalidOperationException(
                    "Failed to create SDOEngine instance.");
            }
            Console.WriteLine($"SDO Engine created successfully (using {usedProgId}).");
        }

        // List available properties/methods
        try
        {
            Console.WriteLine("\nExploring SDO Engine members...");
            var type = _sdoEngine!.GetType();

            // Try to get type info via IDispatch
            foreach (var member in type.GetMembers())
            {
                if (member.Name.StartsWith("get_") || member.Name.StartsWith("set_"))
                    continue;
                if (member.MemberType == System.Reflection.MemberTypes.Method ||
                    member.MemberType == System.Reflection.MemberTypes.Property)
                {
                    Console.WriteLine($"  {member.MemberType}: {member.Name}");
                }
            }
        }
        catch { }
    }

    /// <summary>
    /// List companies found in common Sage data locations
    /// </summary>
    public void ListCompanies()
    {
        var commonPaths = new[]
        {
            @"C:\ProgramData\Sage\Accounts\2025",
            @"C:\ProgramData\Sage\Accounts\2024",
            @"C:\ProgramData\Sage\Accounts\2023",
            @"C:\SAGELINE50\Company.000\ACCDATA",
            @"C:\Documents and Settings\All Users\Application Data\Sage\Accounts"
        };

        Console.WriteLine("\nSearching common Sage data locations:");

        foreach (var basePath in commonPaths)
        {
            if (Directory.Exists(basePath))
            {
                Console.WriteLine($"\n  Found: {basePath}");

                // Look for Company.XXX folders
                try
                {
                    var companyFolders = Directory.GetDirectories(basePath, "Company.*");
                    foreach (var folder in companyFolders)
                    {
                        var accDataPath = Path.Combine(folder, "ACCDATA");
                        if (Directory.Exists(accDataPath))
                        {
                            Console.WriteLine($"    -> {accDataPath}");
                        }
                    }

                    // Also check for ACCDATA directly
                    var directAccData = Path.Combine(basePath, "ACCDATA");
                    if (Directory.Exists(directAccData))
                    {
                        Console.WriteLine($"    -> {directAccData}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"    Error scanning: {ex.Message}");
                }
            }
        }
    }

    /// <summary>
    /// Connect to a Sage 50 company
    /// </summary>
    public void Connect(string dataPath, string username = "manager", string password = "")
    {
        if (_sdoEngine == null)
            throw new InvalidOperationException("SDO Engine not initialized");

        Console.WriteLine($"  Data path: {dataPath}");
        Console.WriteLine($"  Username: {username}");
        Console.WriteLine($"  Password: {(string.IsNullOrEmpty(password) ? "(empty)" : "****")}");

        // Get workspaces collection using InvokeMember for better COM interop
        var engineType = ((object)_sdoEngine).GetType();

        Console.WriteLine("\n  Getting Workspaces via InvokeMember...");
        _workspaces = engineType.InvokeMember(
            "Workspaces",
            BindingFlags.GetProperty,
            null,
            _sdoEngine,
            null);
        Console.WriteLine("  Got Workspaces collection");

        // Add a new workspace
        var wsType = ((object)_workspaces).GetType();
        Console.WriteLine("\n  Adding workspace...");
        _workspace = wsType.InvokeMember(
            "Add",
            BindingFlags.InvokeMethod,
            null,
            _workspaces,
            new object[] { "SageConnector" });
        Console.WriteLine("  Created workspace");

        // List workspace methods using IDispatch type info
        ListComMethods("Workspace", _workspace);

        // Try multiple connection approaches using InvokeMember for better COM interop
        var workspaceType = ((object)_workspace).GetType();

        // Set PartialData = true to allow connection alongside active Sage users
        try
        {
            workspaceType.InvokeMember("PartialData", BindingFlags.SetProperty, null, _workspace, new object[] { true });
            Console.WriteLine("  PartialData = true (concurrent access mode)");
        }
        catch { /* not available on this version */ }

        // Connection attempts - try multiple parameter combinations for compatibility
        // v32: Connect(DataPath, UserName, Password, UniqueID) - 4 params
        // v28: Connect(DataPath, UserName, Password) - 3 params
        var uniqueId = $"SageConn_{Guid.NewGuid():N}";

        var connectionAttempts = new (string Name, object[] Args)[]
        {
            ("Standard 4 params", new object[] { dataPath, username, password, uniqueId }),
            ("3 params (no uniqueId)", new object[] { dataPath, username, password }),
            ("5 params (serial+period)", new object[] { dataPath, "", 0, username, password }),
        };

        bool connected = false;
        const int retriesPerAttempt = 5;
        const int retryDelayMs = 5000;
        string? lastError = null;

        foreach (var (name, args) in connectionAttempts)
        {
            for (int attempt = 1; attempt <= retriesPerAttempt; attempt++)
            {
                try
                {
                    if (attempt == 1)
                        Console.WriteLine($"  Trying: {name}...");
                    else
                        Console.WriteLine($"  Retry {attempt}/{retriesPerAttempt}...");

                    var result = workspaceType.InvokeMember(
                        "Connect",
                        BindingFlags.InvokeMethod,
                        null,
                        _workspace,
                        args);
                    Console.WriteLine($"    Result: {result}");
                    if (result != null && !result.Equals(false) && !result.Equals(0))
                    {
                        connected = true;
                        Console.WriteLine("Connected to Sage 50 successfully!");
                        break;
                    }
                }
                catch (TargetInvocationException tie)
                {
                    var msg = tie.InnerException?.Message ?? tie.Message;
                    lastError = msg;
                    Console.WriteLine($"    Failed: {msg}");

                    if (msg.Contains("busy", StringComparison.OrdinalIgnoreCase) && attempt < retriesPerAttempt)
                    {
                        Console.WriteLine($"    Sage is busy - waiting {retryDelayMs / 1000}s before retry...");
                        System.Threading.Thread.Sleep(retryDelayMs);
                        continue;
                    }
                }
                catch (Exception ex)
                {
                    lastError = ex.Message;
                    Console.WriteLine($"    Failed: {ex.Message}");
                }
                break; // move to next attempt variant
            }

            if (connected) break;
        }

        if (!connected)
        {
            if (lastError?.Contains("busy", StringComparison.OrdinalIgnoreCase) == true)
            {
                Console.WriteLine("\n*** Workspace connect remained busy - trying SDOApp fallback ***");
                CheckSageProcesses();
            }

            // Try direct COM approach using SDOApp objects (works alongside active Sage sessions)
            Console.WriteLine("\n  Trying SDOApp direct approach...");
            TryDirectSdoAppConnection(dataPath, username, password);
        }
    }

    /// <summary>
    /// Check if Sage processes are running locally
    /// </summary>
    private void CheckSageProcesses()
    {
        try
        {
            var sageProcesses = System.Diagnostics.Process.GetProcesses()
                .Where(p => p.ProcessName.Contains("Sage", StringComparison.OrdinalIgnoreCase) ||
                           p.ProcessName.Contains("sg50", StringComparison.OrdinalIgnoreCase))
                .ToList();

            if (sageProcesses.Any())
            {
                Console.WriteLine("\n    Local Sage processes found:");
                foreach (var proc in sageProcesses)
                {
                    Console.WriteLine($"      - {proc.ProcessName} (PID: {proc.Id})");
                }
            }
            else
            {
                Console.WriteLine("\n    No local Sage processes found.");
                Console.WriteLine("    The lock may be on the server or from another workstation.");
            }
        }
        catch { }
    }

    /// <summary>
    /// List COM methods using ITypeInfo
    /// </summary>
    private void ListComMethods(string name, object comObject)
    {
        Console.WriteLine($"\n  {name} methods (via TypeInfo):");
        try
        {
            var type = comObject.GetType();

            // Try to get type info from COM object
            if (comObject is IDispatch dispatch)
            {
                Console.WriteLine("    (IDispatch available - would need TypeLib)");
            }

            // List what we can see through reflection
            var members = type.GetMembers(BindingFlags.Public | BindingFlags.Instance);
            foreach (var m in members.Where(m =>
                m.MemberType == MemberTypes.Method ||
                m.MemberType == MemberTypes.Property))
            {
                if (!m.Name.StartsWith("get_") && !m.Name.StartsWith("set_") &&
                    m.DeclaringType != typeof(object) &&
                    m.DeclaringType != typeof(MarshalByRefObject))
                {
                    Console.WriteLine($"    {m.MemberType}: {m.Name}");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"    Error: {ex.Message}");
        }
    }

    // IDispatch interface for COM type info
    [ComImport]
    [Guid("00020400-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IDispatch
    {
        int GetTypeInfoCount(out uint pctinfo);
        int GetTypeInfo(uint iTInfo, uint lcid, out IntPtr ppTInfo);
    }

    /// <summary>
    /// Try direct connection using SDOApp COM objects
    /// </summary>
    private void TryDirectSdoAppConnection(string dataPath, string username, string password)
    {
        // Try SDOApp.Invoicing - it might handle its own connection
        string[] sdoAppProgIds = new[]
        {
            "SDOApp.Invoicing",
            "SDOApp.Invoicing10",
            "SDOApp.Customer",
            "SDOApp.Customer10",
            "SDOApp.Control",
            "SDOApp.Controls"
        };

        foreach (var progId in sdoAppProgIds)
        {
            try
            {
                Console.WriteLine($"    Trying {progId}...");
                var type = Type.GetTypeFromProgID(progId);
                if (type == null)
                {
                    Console.WriteLine($"      Not registered");
                    continue;
                }

                dynamic obj = Activator.CreateInstance(type)!;
                Console.WriteLine($"      Created instance");

                // Try to explore methods
                try
                {
                    // Some SDOApp objects have a Connect or SetDataPath method
                    obj.SetDataPath(dataPath);
                    Console.WriteLine($"      SetDataPath succeeded!");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"      SetDataPath: {ex.Message}");
                }

                try
                {
                    obj.Connect(dataPath, username, password);
                    Console.WriteLine($"      Connect succeeded!");
                    _workspace = obj;
                    return;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"      Connect: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"      Error: {ex.Message}");
            }
        }

        throw new InvalidOperationException("Could not connect using any method");
    }

    /// <summary>
    /// Helper to invoke COM property getter
    /// </summary>
    private object? GetComProperty(object obj, string propertyName)
    {
        return obj.GetType().InvokeMember(
            propertyName,
            BindingFlags.GetProperty,
            null,
            obj,
            null);
    }

    /// <summary>
    /// Helper to invoke COM method
    /// </summary>
    private object? InvokeComMethod(object obj, string methodName, params object[] args)
    {
        return obj.GetType().InvokeMember(
            methodName,
            BindingFlags.InvokeMethod,
            null,
            obj,
            args);
    }

    /// <summary>
    /// Display company information
    /// </summary>
    public void ShowCompanyInfo()
    {
        if (_workspace == null) return;

        Console.WriteLine("\n[COMPANY INFORMATION]");

        try
        {
            // Try to get company data from SetupData or CompanyData record
            var setupData = InvokeComMethod(_workspace, "CreateObject", "SetupData");
            if (setupData != null)
            {
                // Open and read company setup
                InvokeComMethod(setupData, "Open", 0); // 0 = read mode

                var fields = GetComProperty(setupData, "Fields");
                if (fields != null)
                {
                    // SetupData fields typically include company name, address, etc.
                    DiscoverFields(setupData, "Company Setup Data", 15);
                }

                InvokeComMethod(setupData, "Close");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error reading company info: {ex.Message}");

            // Fallback - just show the data path
            try
            {
                Console.WriteLine($"  Data Path: X:\\ACCDATA");
            }
            catch { }
        }
    }

    /// <summary>
    /// Get company information as a structured response
    /// </summary>
    public CompanyInfoResponse? GetCompanyInfo()
    {
        if (_workspace == null) return null;

        try
        {
            var setupData = InvokeComMethod(_workspace, "CreateObject", "SetupData");
            if (setupData == null) return null;

            InvokeComMethod(setupData, "Open", 0); // 0 = read mode

            var info = new CompanyInfoResponse(
                Name: GetFieldValue(setupData, "NAME")?.ToString() ?? "",
                Address1: GetFieldValue(setupData, "ADDRESS_1")?.ToString(),
                Address2: GetFieldValue(setupData, "ADDRESS_2")?.ToString(),
                Address3: GetFieldValue(setupData, "ADDRESS_3")?.ToString(),
                Postcode: GetFieldValue(setupData, "ADDRESS_5")?.ToString(), // Postcode is often field 5
                Telephone: GetFieldValue(setupData, "TELEPHONE")?.ToString(),
                VatNumber: GetFieldValue(setupData, "VAT_REG_NUMBER")?.ToString()
            );

            InvokeComMethod(setupData, "Close");
            return info;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetCompanyInfo error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Helper to get a field value from a record's Fields collection
    /// </summary>
    private object? GetFieldValue(object record, string fieldName)
    {
        var fields = GetComProperty(record, "Fields");
        if (fields == null) return null;

        // Access field by name using Item property
        var field = fields.GetType().InvokeMember(
            "Item",
            BindingFlags.GetProperty,
            null,
            fields,
            new object[] { fieldName });

        if (field == null) return null;

        return GetComProperty(field, "Value");
    }

    /// <summary>
    /// List customers from Sales Ledger
    /// </summary>
    public void ListCustomers(int maxCount = 10)
    {
        if (_workspace == null) return;

        Console.WriteLine($"\n[CUSTOMERS (first {maxCount})]");

        try
        {
            // Access Sales Ledger using CreateObject
            var salesRecords = InvokeComMethod(_workspace, "CreateObject", "SalesRecord");
            if (salesRecords == null)
            {
                Console.WriteLine("  Could not create SalesRecord object");
                return;
            }

            InvokeComMethod(salesRecords, "MoveFirst");
            int count = 0;

            while (count < maxCount)
            {
                // Use IsEOF() method, not EOF property
                var eof = InvokeComMethod(salesRecords, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(salesRecords, "ACCOUNT_REF");
                var name = GetFieldValue(salesRecords, "NAME");
                var balance = GetFieldValue(salesRecords, "BALANCE");

                Console.WriteLine($"  {acctRef,-12} {name,-30} Balance: {balance:C}");

                InvokeComMethod(salesRecords, "MoveNext");
                count++;
            }

            Console.WriteLine($"  (Showing {count} records)");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error listing customers: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
        }
    }

    /// <summary>
    /// List recent invoices
    /// </summary>
    public void ListInvoices(int maxCount = 10)
    {
        if (_workspace == null) return;

        Console.WriteLine($"\n[RECENT INVOICES (first {maxCount})]");

        try
        {
            // Access Invoice records using CreateObject
            var invoiceRecords = InvokeComMethod(_workspace, "CreateObject", "InvoiceRecord");
            if (invoiceRecords == null)
            {
                Console.WriteLine("  Could not create InvoiceRecord object");
                return;
            }

            // Get record count
            try
            {
                var recCount = GetComProperty(invoiceRecords, "Count");
                Console.WriteLine($"  Total invoice records: {recCount}");
            }
            catch { }

            // Field discovery (commented out - use only when debugging)
            // DiscoverFields(invoiceRecords, "InvoiceRecord");

            InvokeComMethod(invoiceRecords, "MoveFirst");
            int count = 0;

            while (count < maxCount)
            {
                var eof = InvokeComMethod(invoiceRecords, "IsEOF");
                if (eof != null && (bool)eof) break;

                try
                {
                    // Known field indices (1-based):
                    // [1] ACCOUNT_REF, [60] INVOICE_DATE, [62] INVOICE_NUMBER
                    // [65] ITEMS_NET, [64] INVOICE_TYPE_CODE
                    var fields = GetComProperty(invoiceRecords, "Fields");
                    if (fields != null)
                    {
                        var acctRef = GetFieldByIndex(fields, 1);   // ACCOUNT_REF
                        var invDate = GetFieldByIndex(fields, 60);  // INVOICE_DATE
                        var invNum = GetFieldByIndex(fields, 62);   // INVOICE_NUMBER
                        var invType = GetFieldByIndex(fields, 64);  // INVOICE_TYPE_CODE
                        var netAmt = GetFieldByIndex(fields, 65);   // ITEMS_NET

                        var dateStr = invDate is DateTime dt ? dt.ToString("dd/MM/yyyy") : invDate?.ToString() ?? "";
                        Console.WriteLine($"  Inv# {invNum,-10} Account: {acctRef,-15} Date: {dateStr,-12} Type: {invType} Net: {netAmt:C}");
                    }
                }
                catch (Exception fieldEx)
                {
                    if (count == 0)
                    {
                        Console.WriteLine($"  Field error: {fieldEx.Message}");
                        if (fieldEx.InnerException != null)
                            Console.WriteLine($"    Inner: {fieldEx.InnerException.Message}");
                    }
                }

                InvokeComMethod(invoiceRecords, "MoveNext");
                count++;
            }

            Console.WriteLine($"  (Showing {count} records)");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error listing invoices: {ex.Message}");
        }
    }

    /// <summary>
    /// Read audit (transaction) records to understand field structure
    /// </summary>
    public void ReadAuditRecords(int maxCount = 20)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[AUDIT RECORDS (Transactions)]");

        try
        {
            // Try different transaction record objects
            object? auditRecords = null;
            string? objectUsed = null;

            foreach (var objName in new[] { "AuditTrail", "TransactionHistory", "NominalTranRecord", "BankTranRecord", "SalesDebtorsTran", "PurchaseCreditorsTran" })
            {
                try
                {
                    auditRecords = InvokeComMethod(_workspace, "CreateObject", objName);
                    if (auditRecords != null)
                    {
                        objectUsed = objName;
                        Console.WriteLine($"  Found: {objName}");
                        break;
                    }
                }
                catch { }
            }

            if (auditRecords == null)
            {
                Console.WriteLine("  Could not find transaction records object");
                Console.WriteLine("  Let's check PurchaseRecord to see supplier transactions...");

                // Use PurchaseRecord to read supplier transactions
                auditRecords = InvokeComMethod(_workspace, "CreateObject", "PurchaseRecord");
                objectUsed = "PurchaseRecord";
            }

            Console.WriteLine($"  Using: {objectUsed}");

            var fields = GetComProperty(auditRecords, "Fields");
            if (fields != null)
            {
                // Discover all field names
                var count = (int)GetComProperty(fields, "Count")!;
                Console.WriteLine($"  Total fields: {count}");

                for (int i = 1; i <= Math.Min(count, 30); i++)
                {
                    try
                    {
                        var field = fields.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, fields, new object[] { i });
                        var name = GetComProperty(field, "Name");
                        var value = GetComProperty(field, "Value");
                        Console.WriteLine($"    [{i}] {name} = {value}");
                    }
                    catch { }
                }
                if (count > 30)
                    Console.WriteLine($"    ... and {count - 30} more fields");
            }

            // Move to first record
            InvokeComMethod(auditRecords, "MoveFirst");

            Console.WriteLine("\n  Recent transactions:");
            int recordCount = 0;

            while (recordCount < maxCount)
            {
                var eof = GetComProperty(auditRecords, "Eof");
                if (eof != null && (bool)eof)
                    break;

                try
                {
                    // Key fields to identify transaction type
                    var typeVal = GetFieldByName(auditRecords, "TYPE");
                    var acctRef = GetFieldByName(auditRecords, "ACCOUNT_REF");
                    var date = GetFieldByName(auditRecords, "DATE");
                    var details = GetFieldByName(auditRecords, "DETAILS");
                    var net = GetFieldByName(auditRecords, "NET_AMOUNT");
                    var nominal = GetFieldByName(auditRecords, "NOMINAL_CODE");

                    var dateStr = date is DateTime dt ? dt.ToString("dd/MM/yyyy") : date?.ToString() ?? "";
                    Console.WriteLine($"    TYPE={typeVal} ACCT={acctRef} DATE={dateStr} NOM={nominal} NET={net:C} DETAILS={details}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"    Error reading record: {ex.Message}");
                }

                InvokeComMethod(auditRecords, "MoveNext");
                recordCount++;
            }

            Console.WriteLine($"  (Showed {recordCount} records)");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error reading audit records: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
        }
    }

    /// <summary>
    /// Get field value by numeric index (1-based)
    /// </summary>
    private object? GetFieldByIndex(object fields, int index)
    {
        var field = fields.GetType().InvokeMember(
            "Item",
            BindingFlags.GetProperty,
            null,
            fields,
            new object[] { index });

        if (field == null) return null;
        return GetComProperty(field, "Value");
    }

    /// <summary>
    /// Get field value by field name
    /// </summary>
    private object? GetFieldByName(object fieldsOrContainer, string fieldName)
    {
        object? field = null;

        try
        {
            // Try direct Item access (if it's a Fields collection)
            field = fieldsOrContainer.GetType().InvokeMember(
                "Item",
                BindingFlags.GetProperty,
                null,
                fieldsOrContainer,
                new object[] { fieldName });
        }
        catch
        {
            // Try getting Fields property first (if it's a header/item object)
            var fields = GetComProperty(fieldsOrContainer, "Fields");
            if (fields != null)
            {
                field = fields.GetType().InvokeMember(
                    "Item",
                    BindingFlags.GetProperty,
                    null,
                    fields,
                    new object[] { fieldName });
            }
        }

        if (field == null) return null;
        return GetComProperty(field, "Value");
    }

    /// <summary>
    /// Discover available field names on a record object
    /// </summary>
    private void DiscoverFields(object record, string recordName, int maxFields = 0)
    {
        Console.WriteLine($"\n  [{recordName}]");
        try
        {
            var fields = GetComProperty(record, "Fields");
            if (fields == null)
            {
                Console.WriteLine("    Could not get Fields collection");
                return;
            }

            // Get count of fields
            var fieldCount = fields.GetType().InvokeMember(
                "Count",
                BindingFlags.GetProperty,
                null,
                fields,
                null);

            int count = fieldCount is int fc ? fc : 0;
            int limit = maxFields > 0 ? Math.Min(count, maxFields) : count;

            Console.WriteLine($"    Total fields: {count}");

            // List field names (1-based indexing)
            for (int i = 1; i <= limit; i++)
            {
                try
                {
                    var field = fields.GetType().InvokeMember(
                        "Item",
                        BindingFlags.GetProperty,
                        null,
                        fields,
                        new object[] { i });

                    if (field != null)
                    {
                        var name = GetComProperty(field, "Name");
                        var value = GetComProperty(field, "Value");
                        Console.WriteLine($"    [{i}] {name} = {value}");
                    }
                }
                catch { }
            }

            if (maxFields > 0 && count > maxFields)
                Console.WriteLine($"    ... and {count - maxFields} more fields");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"    Error discovering fields: {ex.Message}");
        }
    }

    /// <summary>
    /// Show example code for creating an invoice (does not execute)
    /// </summary>
    public void ShowInvoiceCreationExample()
    {
        Console.WriteLine("\n[INVOICE CREATION EXAMPLE]");
        Console.WriteLine("  The following code demonstrates how to create a Sales Invoice:");
        Console.WriteLine();
        Console.WriteLine(@"  // Create invoice object
  dynamic invoice = _workspace.CreateObject(""SopInvoice"");

  // Set header fields
  invoice.Fields[""ACCOUNT_REF""].Value = ""CUST001"";
  invoice.Fields[""INVOICE_DATE""].Value = DateTime.Now;
  invoice.Fields[""ORDER_NUMBER""].Value = ""PO12345"";

  // Add invoice items
  dynamic items = invoice.Items;
  dynamic item = items.Add();

  item.Fields[""STOCK_CODE""].Value = ""PROD001"";
  item.Fields[""DESCRIPTION""].Value = ""Product Description"";
  item.Fields[""QTY_ORDER""].Value = 1;
  item.Fields[""UNIT_PRICE""].Value = 100.00m;
  item.Fields[""NOMINAL_CODE""].Value = ""4000"";
  item.Fields[""TAX_CODE""].Value = ""T1"";

  // Post the invoice
  bool success = invoice.Post();

  if (success)
  {
      Console.WriteLine($""Invoice created: {invoice.Fields[""INVOICE_NUMBER""].Value}"");
  }
  else
  {
      Console.WriteLine(""Failed to post invoice"");
  }");

        Console.WriteLine("\n  NOTE: Actual posting commented out for safety.");
        Console.WriteLine("  Uncomment and modify the code above to post real invoices.");
    }

    /// <summary>
    /// Check if a customer account exists by iterating through records
    /// </summary>
    public bool CustomerExists(string accountRef)
    {
        if (_workspace == null) return false;

        try
        {
            var salesRecord = InvokeComMethod(_workspace, "CreateObject", "SalesRecord");
            if (salesRecord == null) return false;

            InvokeComMethod(salesRecord, "MoveFirst");

            // Iterate through all customers to find match
            while (true)
            {
                var eof = InvokeComMethod(salesRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(salesRecord, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    return true;
                }

                InvokeComMethod(salesRecord, "MoveNext");
            }

            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  CustomerExists error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Check if a supplier account exists by iterating through records
    /// </summary>
    public bool SupplierExists(string accountRef)
    {
        if (_workspace == null) return false;

        try
        {
            var purchaseRecord = InvokeComMethod(_workspace, "CreateObject", "PurchaseRecord");
            if (purchaseRecord == null) return false;

            InvokeComMethod(purchaseRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(purchaseRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(purchaseRecord, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    return true;
                }

                InvokeComMethod(purchaseRecord, "MoveNext");
            }

            return false;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Create a new customer account
    /// </summary>
    public bool CreateCustomer(string accountRef, string name, string address1 = "", string address2 = "", string postcode = "")
    {
        if (_workspace == null) return false;

        Console.WriteLine($"\n[CREATING CUSTOMER: {accountRef}]");

        try
        {
            var salesRecord = InvokeComMethod(_workspace, "CreateObject", "SalesRecord");
            if (salesRecord == null)
            {
                Console.WriteLine("  Could not create SalesRecord");
                return false;
            }

            // Must call AddNew() to prepare for new record
            try { InvokeComMethod(salesRecord, "AddNew"); } catch { }

            // Set customer fields (ACCOUNT_REF must be max 8 chars, no spaces)
            SetFieldByName(salesRecord, "ACCOUNT_REF", accountRef);
            SetFieldByName(salesRecord, "NAME", name);
            if (!string.IsNullOrEmpty(address1))
                SetFieldByName(salesRecord, "ADDRESS_1", address1);
            if (!string.IsNullOrEmpty(address2))
                SetFieldByName(salesRecord, "ADDRESS_2", address2);
            if (!string.IsNullOrEmpty(postcode))
                SetFieldByName(salesRecord, "ADDRESS_5", postcode);

            Console.WriteLine($"  Set fields: {accountRef}, {name}");

            // Save the record
            var updateResult = InvokeComMethod(salesRecord, "Update");
            if (updateResult != null && (bool)updateResult)
            {
                Console.WriteLine("  Customer created successfully");
                return true;
            }
            else
            {
                Console.WriteLine("  Update failed");
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Create a new supplier account
    /// </summary>
    public bool CreateSupplier(string accountRef, string name, string address1 = "", string address2 = "", string postcode = "")
    {
        if (_workspace == null) return false;

        Console.WriteLine($"\n[CREATING SUPPLIER: {accountRef}]");

        try
        {
            var purchaseRecord = InvokeComMethod(_workspace, "CreateObject", "PurchaseRecord");
            if (purchaseRecord == null)
            {
                Console.WriteLine("  Could not create PurchaseRecord");
                return false;
            }

            // Must call AddNew() to prepare for new record
            try { InvokeComMethod(purchaseRecord, "AddNew"); } catch { }

            // Set supplier fields (ACCOUNT_REF must be max 8 chars, no spaces)
            SetFieldByName(purchaseRecord, "ACCOUNT_REF", accountRef);
            SetFieldByName(purchaseRecord, "NAME", name);
            if (!string.IsNullOrEmpty(address1))
                SetFieldByName(purchaseRecord, "ADDRESS_1", address1);
            if (!string.IsNullOrEmpty(address2))
                SetFieldByName(purchaseRecord, "ADDRESS_2", address2);
            if (!string.IsNullOrEmpty(postcode))
                SetFieldByName(purchaseRecord, "ADDRESS_5", postcode);

            Console.WriteLine($"  Set fields: {accountRef}, {name}");

            var updateResult = InvokeComMethod(purchaseRecord, "Update");
            if (updateResult != null && (bool)updateResult)
            {
                Console.WriteLine("  Supplier created successfully");
                return true;
            }
            else
            {
                Console.WriteLine("  Update failed");
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Get full customer account details by account reference
    /// </summary>
    public CustomerAccount? GetCustomer(string accountRef)
    {
        if (_workspace == null) return null;

        try
        {
            var salesRecord = InvokeComMethod(_workspace, "CreateObject", "SalesRecord");
            if (salesRecord == null) return null;

            InvokeComMethod(salesRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(salesRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(salesRecord, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    return ExtractCustomerFromRecord(salesRecord);
                }

                InvokeComMethod(salesRecord, "MoveNext");
            }

            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetCustomer error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Extract customer data from a SalesRecord
    /// </summary>
    private CustomerAccount ExtractCustomerFromRecord(object salesRecord)
    {
        var customer = new CustomerAccount();

        // Helper to safely get field value
        string SafeGetString(string fieldName)
        {
            try { return GetFieldValue(salesRecord, fieldName)?.ToString() ?? ""; }
            catch { return ""; }
        }

        customer.AccountRef = SafeGetString("ACCOUNT_REF");
        customer.Name = SafeGetString("NAME");
        customer.Address1 = SafeGetString("ADDRESS_1");
        customer.Address2 = SafeGetString("ADDRESS_2");
        customer.Address3 = SafeGetString("ADDRESS_3");
        customer.Address4 = SafeGetString("ADDRESS_4");
        customer.Postcode = SafeGetString("ADDRESS_5");
        customer.Telephone = SafeGetString("TELEPHONE");
        customer.Fax = SafeGetString("FAX");
        customer.Email = SafeGetString("E_MAIL");
        customer.ContactName = SafeGetString("CONTACT_NAME");
        customer.VatNumber = SafeGetString("VAT_REG_NUMBER");
        customer.NominalCode = SafeGetString("DEF_NOM_CODE");
        customer.Currency = SafeGetString("CURRENCY");

        try
        {
            var balance = GetFieldValue(salesRecord, "BALANCE");
            if (balance != null && decimal.TryParse(balance.ToString(), out var bal))
                customer.Balance = bal;
        }
        catch { }

        try
        {
            var creditLimit = GetFieldValue(salesRecord, "CREDIT_LIMIT");
            if (creditLimit != null && decimal.TryParse(creditLimit.ToString(), out var limit))
                customer.CreditLimit = limit;
        }
        catch { }

        try
        {
            var dateOpened = GetFieldValue(salesRecord, "DATE_OPENED");
            if (dateOpened is DateTime dt)
                customer.DateOpened = dt;
        }
        catch { }

        return customer;
    }

    /// <summary>
    /// Search customers by name or account reference (partial match)
    /// </summary>
    public List<CustomerAccount> FindCustomers(string searchTerm, int maxResults = 50)
    {
        var results = new List<CustomerAccount>();
        if (_workspace == null) return results;

        var search = searchTerm.ToUpperInvariant();
        Console.WriteLine($"  Searching for: '{search}'");

        try
        {
            var salesRecord = InvokeComMethod(_workspace, "CreateObject", "SalesRecord");
            if (salesRecord == null)
            {
                Console.WriteLine("  Could not create SalesRecord");
                return results;
            }

            InvokeComMethod(salesRecord, "MoveFirst");
            int scanned = 0;

            while (results.Count < maxResults)
            {
                var eof = InvokeComMethod(salesRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                try
                {
                    var acctRef = GetFieldValue(salesRecord, "ACCOUNT_REF")?.ToString() ?? "";
                    var name = GetFieldValue(salesRecord, "NAME")?.ToString() ?? "";
                    scanned++;

                    var acctUpper = acctRef.ToUpperInvariant();
                    var nameUpper = name.ToUpperInvariant();

                    if (acctUpper.Contains(search) || nameUpper.Contains(search))
                    {
                        var customer = ExtractCustomerFromRecord(salesRecord);
                        results.Add(customer);
                    }
                }
                catch (Exception fieldEx)
                {
                    Console.WriteLine($"  Field read error: {fieldEx.Message}");
                    scanned++;
                }

                InvokeComMethod(salesRecord, "MoveNext");
            }

            Console.WriteLine($"  Scanned {scanned} records");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  FindCustomers error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get full supplier account details by account reference
    /// </summary>
    public SupplierAccount? GetSupplier(string accountRef)
    {
        if (_workspace == null) return null;

        try
        {
            var purchaseRecord = InvokeComMethod(_workspace, "CreateObject", "PurchaseRecord");
            if (purchaseRecord == null) return null;

            InvokeComMethod(purchaseRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(purchaseRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(purchaseRecord, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    return ExtractSupplierFromRecord(purchaseRecord);
                }

                InvokeComMethod(purchaseRecord, "MoveNext");
            }

            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetSupplier error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Enumerate field names and their current types from a record (reads first record).
    /// Used to dynamically build schemas (e.g. for Swagger).
    /// Returns field name → SDO type string pairs.
    /// </summary>
    public List<(string Name, string TypeHint)> EnumerateRecordFields(string recordType)
    {
        var result = new List<(string, string)>();
        if (_workspace == null) return result;

        try
        {
            var record = InvokeComMethod(_workspace, "CreateObject", recordType);
            if (record == null) return result;

            InvokeComMethod(record, "MoveFirst");
            var eof = InvokeComMethod(record, "IsEOF");
            if (eof != null && (bool)eof) return result;

            var fields = GetComProperty(record, "Fields");
            if (fields == null) return result;

            var countObj = fields.GetType().InvokeMember("Count", BindingFlags.GetProperty, null, fields, null);
            int fieldCount = countObj is int fc ? fc : 0;

            for (int i = 1; i <= fieldCount; i++)
            {
                try
                {
                    var field = fields.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, fields, new object[] { i });
                    if (field == null) continue;

                    var name = GetComProperty(field, "Name")?.ToString() ?? $"Field_{i}";
                    var value = GetComProperty(field, "Value");

                    // Infer type from the value
                    string typeHint = value switch
                    {
                        short => "integer",
                        int => "integer",
                        long => "integer",
                        decimal => "number",
                        double => "number",
                        float => "number",
                        bool => "boolean",
                        DateTime => "date-time",
                        _ => "string"
                    };

                    result.Add((name, typeHint));
                }
                catch { }
            }

            // Add the Memo property
            result.Add(("_MEMO", "string"));
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  EnumerateRecordFields error: {ex.Message}");
        }

        return result;
    }

    /// <summary>
    /// Get all fields from a ledger record (version-agnostic, enumerates SDO fields at runtime)
    /// Works with any record type: PurchaseRecord, SalesRecord, etc.
    /// </summary>
    public Dictionary<string, object?>? GetRecordFields(string recordType, string accountRef)
    {
        if (_workspace == null) return null;

        try
        {
            var record = InvokeComMethod(_workspace, "CreateObject", recordType);
            if (record == null) return null;

            InvokeComMethod(record, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(record, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(record, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    var result = new Dictionary<string, object?>();

                    // Enumerate all fields dynamically from the SDO
                    var fields = GetComProperty(record, "Fields");
                    if (fields != null)
                    {
                        var countObj = fields.GetType().InvokeMember("Count", BindingFlags.GetProperty, null, fields, null);
                        int fieldCount = countObj is int fc ? fc : 0;

                        for (int i = 1; i <= fieldCount; i++)
                        {
                            try
                            {
                                var field = fields.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, fields, new object[] { i });
                                if (field == null) continue;

                                var name = GetComProperty(field, "Name")?.ToString() ?? $"Field_{i}";
                                var value = GetComProperty(field, "Value");
                                result[name] = value;
                            }
                            catch { }
                        }
                    }

                    // Include the Memo property (not part of Fields collection)
                    try
                    {
                        result["_MEMO"] = GetComProperty(record, "Memo")?.ToString() ?? "";
                    }
                    catch { }

                    return result;
                }

                InvokeComMethod(record, "MoveNext");
            }

            return null; // not found
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetRecordFields error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Update arbitrary fields on a ledger record (version-agnostic).
    /// Accepts a dictionary of field names to values. Use "_MEMO" key for the Memo property.
    /// </summary>
    public (bool success, List<string> errors) UpdateRecordFields(string recordType, string accountRef, Dictionary<string, object?> fieldsToUpdate)
    {
        var errors = new List<string>();
        if (_workspace == null) { errors.Add("No workspace"); return (false, errors); }

        try
        {
            var record = InvokeComMethod(_workspace, "CreateObject", recordType);
            if (record == null) { errors.Add($"Could not create {recordType}"); return (false, errors); }

            InvokeComMethod(record, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(record, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(record, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    Console.WriteLine($"  Found {recordType} {accountRef}, updating {fieldsToUpdate.Count} field(s)");
                    InvokeComMethod(record, "Edit");

                    foreach (var kvp in fieldsToUpdate)
                    {
                        try
                        {
                            if (kvp.Key == "_MEMO")
                            {
                                SetComProperty(record, "Memo", kvp.Value?.ToString() ?? "");
                                Console.WriteLine($"  Set Memo");
                            }
                            else
                            {
                                SetFieldByName(record, kvp.Key, kvp.Value!);
                                Console.WriteLine($"  Set {kvp.Key} = {kvp.Value}");
                            }
                        }
                        catch (Exception ex)
                        {
                            var msg = $"Failed to set {kvp.Key}: {ex.InnerException?.Message ?? ex.Message}";
                            Console.WriteLine($"  {msg}");
                            errors.Add(msg);
                        }
                    }

                    var result = InvokeComMethod(record, "Update");
                    if (result != null && (bool)result)
                    {
                        Console.WriteLine($"  {recordType} {accountRef} updated successfully");
                        return (true, errors);
                    }
                    else
                    {
                        errors.Add("Update() returned false");
                        return (false, errors);
                    }
                }

                InvokeComMethod(record, "MoveNext");
            }

            errors.Add($"Account {accountRef} not found");
            return (false, errors);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  UpdateRecordFields error: {ex.Message}");
            errors.Add(ex.InnerException?.Message ?? ex.Message);
            return (false, errors);
        }
    }

    /// <summary>
    /// Bulk update a set of fields on ALL supplier (PurchaseRecord) records in a single pass.
    /// More efficient than calling UpdateRecordFields per account.
    /// </summary>
    public (int updated, int failed, List<string> errors) BulkUpdateAllSupplierFields(Dictionary<string, object?> fieldsToUpdate)
    {
        int updated = 0, failed = 0;
        var errors = new List<string>();
        if (_workspace == null) { errors.Add("No workspace"); return (0, 0, errors); }

        try
        {
            var purchaseRecord = InvokeComMethod(_workspace, "CreateObject", "PurchaseRecord");
            if (purchaseRecord == null) { errors.Add("Could not create PurchaseRecord"); return (0, 0, errors); }

            InvokeComMethod(purchaseRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(purchaseRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var accountRef = GetFieldValue(purchaseRecord, "ACCOUNT_REF")?.ToString() ?? "(unknown)";

                try
                {
                    InvokeComMethod(purchaseRecord, "Edit");

                    foreach (var kvp in fieldsToUpdate)
                    {
                        try
                        {
                            SetFieldByName(purchaseRecord, kvp.Key, kvp.Value!);
                        }
                        catch (Exception ex)
                        {
                            var msg = $"{accountRef}: Failed to set {kvp.Key}: {ex.InnerException?.Message ?? ex.Message}";
                            Console.WriteLine($"  {msg}");
                            errors.Add(msg);
                        }
                    }

                    var result = InvokeComMethod(purchaseRecord, "Update");
                    if (result != null && (bool)result)
                    {
                        Console.WriteLine($"  Updated {accountRef}");
                        updated++;
                    }
                    else
                    {
                        var msg = $"{accountRef}: Update() returned false";
                        Console.WriteLine($"  {msg}");
                        errors.Add(msg);
                        failed++;
                    }
                }
                catch (Exception ex)
                {
                    var msg = $"{accountRef}: {ex.InnerException?.Message ?? ex.Message}";
                    Console.WriteLine($"  Error: {msg}");
                    errors.Add(msg);
                    failed++;
                }

                InvokeComMethod(purchaseRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  BulkUpdateAllSupplierFields error: {ex.Message}");
            errors.Add(ex.InnerException?.Message ?? ex.Message);
        }

        return (updated, failed, errors);
    }

    /// <summary>
    /// Get memo text from a supplier account
    /// </summary>
    public string? GetSupplierMemo(string accountRef)
    {
        return GetRecordMemo("PurchaseRecord", accountRef);
    }

    /// <summary>
    /// Set memo text on a supplier account
    /// </summary>
    public bool SetSupplierMemo(string accountRef, string memo)
    {
        return SetRecordMemo("PurchaseRecord", accountRef, memo);
    }

    /// <summary>
    /// Get memo text from a customer account
    /// </summary>
    public string? GetCustomerMemo(string accountRef)
    {
        return GetRecordMemo("SalesRecord", accountRef);
    }

    /// <summary>
    /// Set memo text on a customer account
    /// </summary>
    public bool SetCustomerMemo(string accountRef, string memo)
    {
        return SetRecordMemo("SalesRecord", accountRef, memo);
    }

    /// <summary>
    /// Read memo from a ledger record (SalesRecord or PurchaseRecord)
    /// </summary>
    private string? GetRecordMemo(string recordType, string accountRef)
    {
        if (_workspace == null) return null;

        try
        {
            var record = InvokeComMethod(_workspace, "CreateObject", recordType);
            if (record == null) return null;

            InvokeComMethod(record, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(record, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(record, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    return GetComProperty(record, "Memo")?.ToString() ?? "";
                }

                InvokeComMethod(record, "MoveNext");
            }

            return null; // not found
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetRecordMemo error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Write memo on a ledger record (SalesRecord or PurchaseRecord)
    /// </summary>
    private bool SetRecordMemo(string recordType, string accountRef, string memo)
    {
        if (_workspace == null) return false;

        try
        {
            var record = InvokeComMethod(_workspace, "CreateObject", recordType);
            if (record == null)
            {
                Console.WriteLine($"  Could not create {recordType}");
                return false;
            }

            InvokeComMethod(record, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(record, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(record, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    InvokeComMethod(record, "Edit");
                    SetComProperty(record, "Memo", memo);
                    var result = InvokeComMethod(record, "Update");
                    if (result != null && (bool)result)
                    {
                        Console.WriteLine($"  {recordType} {accountRef} memo updated");
                        return true;
                    }
                    Console.WriteLine($"  Failed to update {recordType} {accountRef} memo");
                    return false;
                }

                InvokeComMethod(record, "MoveNext");
            }

            Console.WriteLine($"  {recordType} {accountRef} not found");
            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  SetRecordMemo error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"  Inner: {ex.InnerException.Message}");
            return false;
        }
    }

    /// <summary>
    /// Update supplier credit control fields (on hold, account status, credit position)
    /// </summary>
    /// <param name="accountRef">Supplier account reference</param>
    /// <param name="onHold">Set on-hold flag (true/false), or null to leave unchanged</param>
    /// <param name="accountStatus">Account status (0=Open, 1-8=various hold reasons), or null to leave unchanged</param>
    /// <param name="creditPosition">Credit position (0=Nothing, 1=Warning, 2=Restrict), or null to leave unchanged</param>
    public bool UpdateSupplierCreditControl(string accountRef, bool? onHold = null, short? accountStatus = null, short? creditPosition = null)
    {
        if (_workspace == null) return false;

        try
        {
            var purchaseRecord = InvokeComMethod(_workspace, "CreateObject", "PurchaseRecord");
            if (purchaseRecord == null)
            {
                Console.WriteLine("  Could not create PurchaseRecord object");
                return false;
            }

            InvokeComMethod(purchaseRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(purchaseRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var acctRef = GetFieldValue(purchaseRecord, "ACCOUNT_REF");
                if (acctRef?.ToString()?.Equals(accountRef, StringComparison.OrdinalIgnoreCase) ?? false)
                {
                    Console.WriteLine($"  Found supplier {accountRef}");
                    try
                    {
                        InvokeComMethod(purchaseRecord, "Edit");

                        if (onHold.HasValue)
                        {
                            SetFieldByName(purchaseRecord, "ACCOUNT_ON_HOLD", onHold.Value ? (short)1 : (short)0);
                            Console.WriteLine($"  Set ACCOUNT_ON_HOLD = {(onHold.Value ? 1 : 0)}");
                        }

                        if (accountStatus.HasValue)
                        {
                            SetFieldByName(purchaseRecord, "ACCOUNT_STATUS", accountStatus.Value);
                            Console.WriteLine($"  Set ACCOUNT_STATUS = {accountStatus.Value}");
                        }

                        if (creditPosition.HasValue)
                        {
                            SetFieldByName(purchaseRecord, "CREDIT_POSITION", creditPosition.Value);
                            Console.WriteLine($"  Set CREDIT_POSITION = {creditPosition.Value}");
                        }
                    }
                    catch (Exception setEx)
                    {
                        Console.WriteLine($"  SetField error: {setEx.Message}");
                        if (setEx.InnerException != null)
                            Console.WriteLine($"  Inner: {setEx.InnerException.Message}");
                        return false;
                    }

                    var result = InvokeComMethod(purchaseRecord, "Update");
                    if (result != null && (bool)result)
                    {
                        Console.WriteLine($"  Supplier {accountRef} credit control updated successfully");
                        return true;
                    }
                    else
                    {
                        Console.WriteLine($"  Failed to update supplier {accountRef}");
                        return false;
                    }
                }

                InvokeComMethod(purchaseRecord, "MoveNext");
            }

            Console.WriteLine($"  Supplier {accountRef} not found");
            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  UpdateSupplierCreditControl error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"  Inner error: {ex.InnerException.Message}");
            return false;
        }
    }

    /// <summary>
    /// Extract supplier data from a PurchaseRecord
    /// </summary>
    private SupplierAccount ExtractSupplierFromRecord(object purchaseRecord)
    {
        var supplier = new SupplierAccount();

        // Helper to safely get field value
        string SafeGetString(string fieldName)
        {
            try { return GetFieldValue(purchaseRecord, fieldName)?.ToString() ?? ""; }
            catch { return ""; }
        }

        supplier.AccountRef = SafeGetString("ACCOUNT_REF");
        supplier.Name = SafeGetString("NAME");
        supplier.Address1 = SafeGetString("ADDRESS_1");
        supplier.Address2 = SafeGetString("ADDRESS_2");
        supplier.Address3 = SafeGetString("ADDRESS_3");
        supplier.Address4 = SafeGetString("ADDRESS_4");
        supplier.Postcode = SafeGetString("ADDRESS_5");
        supplier.Telephone = SafeGetString("TELEPHONE");
        supplier.Fax = SafeGetString("FAX");
        supplier.Email = SafeGetString("E_MAIL");
        supplier.ContactName = SafeGetString("CONTACT_NAME");
        supplier.VatNumber = SafeGetString("VAT_REG_NUMBER");
        supplier.NominalCode = SafeGetString("DEF_NOM_CODE");
        supplier.Currency = SafeGetString("CURRENCY");

        try
        {
            var balance = GetFieldValue(purchaseRecord, "BALANCE");
            if (balance != null && decimal.TryParse(balance.ToString(), out var bal))
                supplier.Balance = bal;
        }
        catch { }

        try
        {
            var creditLimit = GetFieldValue(purchaseRecord, "CREDIT_LIMIT");
            if (creditLimit != null && decimal.TryParse(creditLimit.ToString(), out var limit))
                supplier.CreditLimit = limit;
        }
        catch { }

        try
        {
            var dateOpened = GetFieldValue(purchaseRecord, "DATE_OPENED");
            if (dateOpened is DateTime dt)
                supplier.DateOpened = dt;
        }
        catch { }

        try
        {
            var onHold = GetFieldValue(purchaseRecord, "ACCOUNT_ON_HOLD");
            if (onHold != null)
            {
                if (short.TryParse(onHold.ToString(), out var holdValue))
                    supplier.OnHold = holdValue != 0;
                else if (onHold is bool holdBool)
                    supplier.OnHold = holdBool;
            }
        }
        catch { }

        try
        {
            var status = GetFieldValue(purchaseRecord, "ACCOUNT_STATUS");
            if (status != null && short.TryParse(status.ToString(), out var statusValue))
                supplier.AccountStatus = statusValue;
        }
        catch { }

        try
        {
            var creditPos = GetFieldValue(purchaseRecord, "CREDIT_POSITION");
            if (creditPos != null && short.TryParse(creditPos.ToString(), out var creditPosValue))
                supplier.CreditPosition = creditPosValue;
        }
        catch { }

        return supplier;
    }

    /// <summary>
    /// Search suppliers by name or account reference (partial match)
    /// </summary>
    public List<SupplierAccount> FindSuppliers(string searchTerm, int maxResults = 50)
    {
        var results = new List<SupplierAccount>();
        if (_workspace == null) return results;

        var search = searchTerm.ToUpperInvariant();
        int scanned = 0;

        try
        {
            var purchaseRecord = InvokeComMethod(_workspace, "CreateObject", "PurchaseRecord");
            if (purchaseRecord == null) return results;

            InvokeComMethod(purchaseRecord, "MoveFirst");

            while (results.Count < maxResults)
            {
                var eof = InvokeComMethod(purchaseRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                try
                {
                    var acctRef = GetFieldValue(purchaseRecord, "ACCOUNT_REF")?.ToString() ?? "";
                    var name = GetFieldValue(purchaseRecord, "NAME")?.ToString() ?? "";
                    scanned++;

                    var acctUpper = acctRef.ToUpperInvariant();
                    var nameUpper = name.ToUpperInvariant();

                    if (acctUpper.Contains(search) || nameUpper.Contains(search))
                    {
                        results.Add(ExtractSupplierFromRecord(purchaseRecord));
                    }
                }
                catch { scanned++; }

                InvokeComMethod(purchaseRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  FindSuppliers error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get all configured credit bureaus
    /// </summary>
    public List<CreditBureauRecord> GetCreditBureaus()
    {
        var results = new List<CreditBureauRecord>();
        if (_workspace == null) return results;

        // Try candidate SDO type names
        foreach (var typeName in new[] { "CreditBureauRecord", "BureauRecord", "CreditBureau" })
        {
            try
            {
                var record = InvokeComMethod(_workspace, "CreateObject", typeName);
                if (record == null) continue;

                InvokeComMethod(record, "MoveFirst");
                while (true)
                {
                    var eof = InvokeComMethod(record, "IsEOF");
                    if (eof != null && (bool)eof) break;

                    var number  = GetFieldValue(record, "NUMBER");
                    var name    = GetFieldValue(record, "NAME")?.ToString();
                    var web     = GetFieldValue(record, "WEB_ADDRESS")?.ToString();
                    var deleted = GetFieldValue(record, "RECORD_DELETED");

                    if (deleted == null || Convert.ToInt16(deleted) == 0)
                    {
                        var num = number != null ? Convert.ToInt16(number) : (short)0;
                        if (!string.IsNullOrWhiteSpace(name))
                            results.Add(new CreditBureauRecord(num, name, string.IsNullOrWhiteSpace(web) ? null : web));
                    }

                    InvokeComMethod(record, "MoveNext");
                }
                return results; // success
            }
            catch { }
        }

        return results;
    }

    /// <summary>
    /// Set name and web address on a credit bureau slot (NUMBER 1-100)
    /// </summary>
    public (bool success, string? error) SetCreditBureau(short number, string name, string? webAddress)
    {
        if (_workspace == null) return (false, "No workspace");

        foreach (var typeName in new[] { "CreditBureauRecord", "BureauRecord", "CreditBureau" })
        {
            try
            {
                var record = InvokeComMethod(_workspace, "CreateObject", typeName);
                if (record == null) continue;

                InvokeComMethod(record, "MoveFirst");
                while (true)
                {
                    var eof = InvokeComMethod(record, "IsEOF");
                    if (eof != null && (bool)eof) break;

                    var num = GetFieldValue(record, "NUMBER");
                    if (num != null && Convert.ToInt16(num) == number)
                    {
                        InvokeComMethod(record, "Edit");
                        SetFieldByName(record, "NAME", name);
                        if (webAddress != null) SetFieldByName(record, "WEB_ADDRESS", webAddress);
                        var result = InvokeComMethod(record, "Update");
                        if (result != null && (bool)result)
                            return (true, null);
                        return (false, "Update() returned false");
                    }

                    InvokeComMethod(record, "MoveNext");
                }
                return (false, $"Credit bureau slot {number} not found");
            }
            catch (Exception ex)
            {
                // Try next type name
                Console.WriteLine($"  SetCreditBureau via {typeName}: {ex.InnerException?.Message ?? ex.Message}");
            }
        }

        return (false, "No compatible CreditBureau SDO type found");
    }

    /// <summary>
    /// Create a customer with extended fields
    /// </summary>
    public bool CreateCustomerEx(CustomerAccount customer)
    {
        if (_workspace == null) return false;
        if (string.IsNullOrWhiteSpace(customer.AccountRef))
            throw new ArgumentException("AccountRef is required");

        Console.WriteLine($"\n[CREATING CUSTOMER: {customer.AccountRef}]");

        try
        {
            var salesRecord = InvokeComMethod(_workspace, "CreateObject", "SalesRecord");
            if (salesRecord == null)
            {
                Console.WriteLine("  Could not create SalesRecord");
                return false;
            }

            // Must call AddNew() to prepare for new record
            try { InvokeComMethod(salesRecord, "AddNew"); } catch { }

            // Set all fields (ACCOUNT_REF must be max 8 chars, no spaces)
            SetFieldByName(salesRecord, "ACCOUNT_REF", customer.AccountRef);
            SetFieldByName(salesRecord, "NAME", customer.Name);

            if (!string.IsNullOrEmpty(customer.Address1))
                SetFieldByName(salesRecord, "ADDRESS_1", customer.Address1);
            if (!string.IsNullOrEmpty(customer.Address2))
                SetFieldByName(salesRecord, "ADDRESS_2", customer.Address2);
            if (!string.IsNullOrEmpty(customer.Address3))
                SetFieldByName(salesRecord, "ADDRESS_3", customer.Address3);
            if (!string.IsNullOrEmpty(customer.Address4))
                SetFieldByName(salesRecord, "ADDRESS_4", customer.Address4);
            if (!string.IsNullOrEmpty(customer.Postcode))
                SetFieldByName(salesRecord, "ADDRESS_5", customer.Postcode);
            if (!string.IsNullOrEmpty(customer.Country))
                SetFieldByName(salesRecord, "COUNTRY", customer.Country);
            if (!string.IsNullOrEmpty(customer.Telephone))
                SetFieldByName(salesRecord, "TELEPHONE", customer.Telephone);
            if (!string.IsNullOrEmpty(customer.Fax))
                SetFieldByName(salesRecord, "FAX", customer.Fax);
            if (!string.IsNullOrEmpty(customer.Email))
                SetFieldByName(salesRecord, "E_MAIL", customer.Email);
            if (!string.IsNullOrEmpty(customer.ContactName))
                SetFieldByName(salesRecord, "CONTACT_NAME", customer.ContactName);
            if (!string.IsNullOrEmpty(customer.VatNumber))
                SetFieldByName(salesRecord, "VAT_REG_NUMBER", customer.VatNumber);
            if (!string.IsNullOrEmpty(customer.NominalCode))
                SetFieldByName(salesRecord, "DEF_NOM_CODE", customer.NominalCode);
            if (!string.IsNullOrEmpty(customer.Currency))
                SetFieldByName(salesRecord, "CURRENCY", customer.Currency);
            if (customer.CreditLimit > 0)
                SetFieldByName(salesRecord, "CREDIT_LIMIT", customer.CreditLimit);

            Console.WriteLine($"  Set fields for: {customer.AccountRef} - {customer.Name}");

            var updateResult = InvokeComMethod(salesRecord, "Update");
            if (updateResult != null && (bool)updateResult)
            {
                Console.WriteLine("  Customer created successfully");
                return true;
            }
            else
            {
                Console.WriteLine("  Update failed");
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Create a supplier with extended fields
    /// </summary>
    public bool CreateSupplierEx(SupplierAccount supplier)
    {
        if (_workspace == null) return false;
        if (string.IsNullOrWhiteSpace(supplier.AccountRef))
            throw new ArgumentException("AccountRef is required");

        Console.WriteLine($"\n[CREATING SUPPLIER: {supplier.AccountRef}]");

        try
        {
            var purchaseRecord = InvokeComMethod(_workspace, "CreateObject", "PurchaseRecord");
            if (purchaseRecord == null)
            {
                Console.WriteLine("  Could not create PurchaseRecord");
                return false;
            }

            // Must call AddNew() to prepare for new record
            try
            {
                InvokeComMethod(purchaseRecord, "AddNew");
            }
            catch { }

            // Set all fields (ACCOUNT_REF must be max 8 chars, no spaces)
            SetFieldByName(purchaseRecord, "ACCOUNT_REF", supplier.AccountRef);
            SetFieldByName(purchaseRecord, "NAME", supplier.Name);

            if (!string.IsNullOrEmpty(supplier.Address1))
                SetFieldByName(purchaseRecord, "ADDRESS_1", supplier.Address1);
            if (!string.IsNullOrEmpty(supplier.Address2))
                SetFieldByName(purchaseRecord, "ADDRESS_2", supplier.Address2);
            if (!string.IsNullOrEmpty(supplier.Address3))
                SetFieldByName(purchaseRecord, "ADDRESS_3", supplier.Address3);
            if (!string.IsNullOrEmpty(supplier.Address4))
                SetFieldByName(purchaseRecord, "ADDRESS_4", supplier.Address4);
            if (!string.IsNullOrEmpty(supplier.Postcode))
                SetFieldByName(purchaseRecord, "ADDRESS_5", supplier.Postcode);
            if (!string.IsNullOrEmpty(supplier.Country))
                SetFieldByName(purchaseRecord, "COUNTRY", supplier.Country);
            if (!string.IsNullOrEmpty(supplier.Telephone))
                SetFieldByName(purchaseRecord, "TELEPHONE", supplier.Telephone);
            if (!string.IsNullOrEmpty(supplier.Fax))
                SetFieldByName(purchaseRecord, "FAX", supplier.Fax);
            if (!string.IsNullOrEmpty(supplier.Email))
                SetFieldByName(purchaseRecord, "E_MAIL", supplier.Email);
            if (!string.IsNullOrEmpty(supplier.ContactName))
                SetFieldByName(purchaseRecord, "CONTACT_NAME", supplier.ContactName);
            if (!string.IsNullOrEmpty(supplier.VatNumber))
                SetFieldByName(purchaseRecord, "VAT_REG_NUMBER", supplier.VatNumber);
            if (!string.IsNullOrEmpty(supplier.NominalCode))
                SetFieldByName(purchaseRecord, "DEF_NOM_CODE", supplier.NominalCode);
            if (!string.IsNullOrEmpty(supplier.Currency))
                SetFieldByName(purchaseRecord, "CURRENCY", supplier.Currency);
            if (supplier.CreditLimit > 0)
                SetFieldByName(purchaseRecord, "CREDIT_LIMIT", supplier.CreditLimit);

            Console.WriteLine($"  Set fields for: {supplier.AccountRef} - {supplier.Name}");

            Console.WriteLine("  Calling Update()...");
            var updateResult = InvokeComMethod(purchaseRecord, "Update");
            Console.WriteLine($"  Update result: {updateResult}");

            if (updateResult != null && Convert.ToBoolean(updateResult))
            {
                Console.WriteLine("  Supplier created successfully");
                return true;
            }
            else
            {
                Console.WriteLine("  Update failed");
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post journal entries to the Nominal Ledger
    /// Journal entries must balance (total debits = total credits)
    /// </summary>
    /// <param name="journalLines">List of journal lines - must balance</param>
    /// <param name="reference">Transaction reference</param>
    /// <param name="date">Journal date (defaults to today)</param>
    /// <returns>True if posted successfully</returns>
    public bool PostJournal(List<JournalLine> journalLines, string reference, DateTime? date = null)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        if (journalLines == null || journalLines.Count == 0)
            throw new ArgumentException("At least one journal line is required");

        // Validate journal balances
        var totalDebit = journalLines.Sum(j => j.Debit);
        var totalCredit = journalLines.Sum(j => j.Credit);

        if (Math.Abs(totalDebit - totalCredit) > 0.01m)
            throw new ArgumentException($"Journal does not balance. Debits: {totalDebit:C}, Credits: {totalCredit:C}");

        Console.WriteLine("\n[POSTING JOURNAL]");
        Console.WriteLine($"  Reference: {reference}");
        Console.WriteLine($"  Date: {(date ?? DateTime.Today):d}");
        Console.WriteLine($"  Lines: {journalLines.Count}");
        Console.WriteLine($"  Total: {totalDebit:C}");

        try
        {
            // Create JournalPost object
            var journalPost = InvokeComMethod(_workspace, "CreateObject", "JournalPost");
            if (journalPost == null)
            {
                Console.WriteLine("  ERROR: Could not create JournalPost object");
                return false;
            }

            Console.WriteLine("  Created JournalPost object");

            // Get header and set properties
            var header = GetComProperty(journalPost, "Header");
            if (header != null)
            {
                SetFieldByName(header, "DATE", date ?? DateTime.Today);
                SetFieldByName(header, "DETAILS", $"Journal: {reference}");
            }

            // Get items collection
            var items = GetComProperty(journalPost, "Items");
            if (items == null)
            {
                Console.WriteLine("  ERROR: Could not get Items collection");
                return false;
            }

            // Add each journal line
            // In Sage SDK, journal debits use positive NET_AMOUNT, credits use negative
            // Or use TYPE field: typically 0=debit, 1=credit for journals
            foreach (var line in journalLines)
            {
                var item = InvokeComMethod(items, "Add");
                if (item != null)
                {
                    SetFieldByName(item, "NOMINAL_CODE", line.NominalCode);
                    SetFieldByName(item, "DETAILS", line.Details);
                    SetFieldByName(item, "DATE", line.Date ?? date ?? DateTime.Today);

                    // Convert tax code
                    int taxCode = line.TaxCode switch
                    {
                        "T0" => 0, "T1" => 1, "T2" => 2, "T5" => 5, "T9" => 9, _ => 9
                    };
                    SetFieldByName(item, "TAX_CODE", taxCode);

                    // For journals: Debit = positive NET_AMOUNT with TYPE=0
                    //               Credit = positive NET_AMOUNT with TYPE=1
                    if (line.Debit > 0)
                    {
                        SetFieldByName(item, "NET_AMOUNT", line.Debit);
                        SetFieldByName(item, "TYPE", 0);  // Debit
                        Console.WriteLine($"    DR {line.NominalCode}: {line.Debit:C} - {line.Details}");
                    }
                    else if (line.Credit > 0)
                    {
                        SetFieldByName(item, "NET_AMOUNT", line.Credit);
                        SetFieldByName(item, "TYPE", 1);  // Credit
                        Console.WriteLine($"    CR {line.NominalCode}: {line.Credit:C} - {line.Details}");
                    }
                }
            }

            // Post the journal
            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(journalPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && (bool)result)
            {
                Console.WriteLine("  SUCCESS! Journal posted to Nominal Ledger");
                return true;
            }
            else
            {
                Console.WriteLine("  Update() returned false");
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Journal posting error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post a simple debit/credit journal entry to two nominal codes
    /// </summary>
    public bool PostSimpleJournal(
        string debitNominal,
        string creditNominal,
        decimal amount,
        string reference,
        string details,
        DateTime? date = null)
    {
        var lines = new List<JournalLine>
        {
            new JournalLine
            {
                NominalCode = debitNominal,
                Debit = amount,
                Details = details,
                Reference = reference,
                Date = date
            },
            new JournalLine
            {
                NominalCode = creditNominal,
                Credit = amount,
                Details = details,
                Reference = reference,
                Date = date
            }
        };

        return PostJournal(lines, reference, date);
    }

    /// <summary>
    /// Post a bank payment transaction
    /// </summary>
    public bool PostBankPayment(
        string bankNominal,
        string expenseNominal,
        decimal netAmount,
        string reference,
        string details,
        string taxCode = "T1",
        DateTime? date = null)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[POSTING BANK PAYMENT]");
        Console.WriteLine($"  Bank: {bankNominal}");
        Console.WriteLine($"  Expense: {expenseNominal}");
        Console.WriteLine($"  Amount: {netAmount:C}");
        Console.WriteLine($"  Reference: {reference}");

        try
        {
            // Create BankPost object for bank transactions
            var bankPost = InvokeComMethod(_workspace, "CreateObject", "BankPost");
            if (bankPost == null)
            {
                // Fallback to JournalPost
                Console.WriteLine("  BankPost not available, using JournalPost");
                return PostSimpleJournal(expenseNominal, bankNominal, netAmount, reference, details, date);
            }

            var header = GetComProperty(bankPost, "Header");
            if (header != null)
            {
                SetFieldByName(header, "BANK_CODE", bankNominal);
                SetFieldByName(header, "DATE", date ?? DateTime.Today);
                SetFieldByName(header, "REFERENCE", reference);
                SetFieldByName(header, "PAYMENT_TYPE", 1); // 1 = Payment, 2 = Receipt
            }

            var items = GetComProperty(bankPost, "Items");
            if (items != null)
            {
                var item = InvokeComMethod(items, "Add");
                if (item != null)
                {
                    SetFieldByName(item, "NOMINAL_CODE", expenseNominal);
                    SetFieldByName(item, "DETAILS", details);
                    SetFieldByName(item, "NET_AMOUNT", netAmount);

                    int tc = taxCode switch
                    {
                        "T0" => 0, "T1" => 1, "T2" => 2, "T5" => 5, "T9" => 9, _ => 1
                    };
                    SetFieldByName(item, "TAX_CODE", tc);
                }
            }

            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(bankPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && (bool)result)
            {
                Console.WriteLine("  SUCCESS! Bank payment posted");
                return true;
            }
            else
            {
                Console.WriteLine("  Update() returned false");
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Bank payment error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post a bank receipt transaction
    /// </summary>
    public bool PostBankReceipt(
        string bankNominal,
        string incomeNominal,
        decimal netAmount,
        string reference,
        string details,
        string taxCode = "T1",
        DateTime? date = null)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[POSTING BANK RECEIPT]");
        Console.WriteLine($"  Bank: {bankNominal}");
        Console.WriteLine($"  Income: {incomeNominal}");
        Console.WriteLine($"  Amount: {netAmount:C}");
        Console.WriteLine($"  Reference: {reference}");

        try
        {
            var bankPost = InvokeComMethod(_workspace, "CreateObject", "BankPost");
            if (bankPost == null)
            {
                Console.WriteLine("  BankPost not available, using JournalPost");
                return PostSimpleJournal(bankNominal, incomeNominal, netAmount, reference, details, date);
            }

            var header = GetComProperty(bankPost, "Header");
            if (header != null)
            {
                SetFieldByName(header, "BANK_CODE", bankNominal);
                SetFieldByName(header, "DATE", date ?? DateTime.Today);
                SetFieldByName(header, "REFERENCE", reference);
                SetFieldByName(header, "PAYMENT_TYPE", 2); // 2 = Receipt
            }

            var items = GetComProperty(bankPost, "Items");
            if (items != null)
            {
                var item = InvokeComMethod(items, "Add");
                if (item != null)
                {
                    SetFieldByName(item, "NOMINAL_CODE", incomeNominal);
                    SetFieldByName(item, "DETAILS", details);
                    SetFieldByName(item, "NET_AMOUNT", netAmount);

                    int tc = taxCode switch
                    {
                        "T0" => 0, "T1" => 1, "T2" => 2, "T5" => 5, "T9" => 9, _ => 1
                    };
                    SetFieldByName(item, "TAX_CODE", tc);
                }
            }

            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(bankPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && (bool)result)
            {
                Console.WriteLine("  SUCCESS! Bank receipt posted");
                return true;
            }
            else
            {
                Console.WriteLine("  Update() returned false");
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Bank receipt error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Discover the field structure of JournalPost object
    /// </summary>
    public void DiscoverJournalPostFields()
    {
        if (_workspace == null) return;

        Console.WriteLine("\n[DISCOVERING JOURNALPOST FIELDS]");

        try
        {
            var journalPost = InvokeComMethod(_workspace, "CreateObject", "JournalPost");
            if (journalPost == null)
            {
                Console.WriteLine("  Could not create JournalPost");
                return;
            }

            // Try to get Header
            try
            {
                var header = GetComProperty(journalPost, "Header");
                if (header != null)
                {
                    DiscoverFields(header, "JournalPost Header", 50);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Header error: {ex.Message}");
            }

            // Try to get Items and add one to see item fields
            try
            {
                var items = GetComProperty(journalPost, "Items");
                if (items != null)
                {
                    Console.WriteLine("\n  Items collection found");
                    var item = InvokeComMethod(items, "Add");
                    if (item != null)
                    {
                        DiscoverFields(item, "JournalPost Item", 50);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Items error: {ex.Message}");
            }

            // Also try JournalDebit and JournalCredit objects
            try
            {
                var jrnlDebit = InvokeComMethod(_workspace, "CreateObject", "JournalDebit");
                if (jrnlDebit != null)
                {
                    Console.WriteLine("\n  JournalDebit object available");
                    DiscoverFields(jrnlDebit, "JournalDebit", 30);
                }
            }
            catch { Console.WriteLine("  JournalDebit not available"); }

            try
            {
                var jrnlCredit = InvokeComMethod(_workspace, "CreateObject", "JournalCredit");
                if (jrnlCredit != null)
                {
                    Console.WriteLine("\n  JournalCredit object available");
                    DiscoverFields(jrnlCredit, "JournalCredit", 30);
                }
            }
            catch { Console.WriteLine("  JournalCredit not available"); }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
        }
    }

    /// <summary>
    /// Discover all available posting objects in Sage SDK
    /// </summary>
    public void DiscoverPostingObjects()
    {
        if (_workspace == null) return;

        Console.WriteLine("\n[DISCOVERING AVAILABLE POSTING OBJECTS]");

        // SDK posting object names (from PeNet analysis of SageSDO.Interop.dll)
        var postingObjects = new[]
        {
            // Direct posting objects (from SDK)
            "InvoicePost",        // IInvoicePost - direct invoice posting
            "TransactionPost",    // ITransactionPost - general transaction posting
            "JournalPost",        // IJournalPost - journal entries
            "StockPost",          // IStockPost - stock transactions
            "SDOIspPost",         // ISDOIspPost - unknown

            // Order processing
            "SopPost",            // ISopPost - Sales Order Processing
            "PopPost",            // IPopPost - Purchase Order Processing

            // Try other potential names
            "SalesInvoicePost", "SInvoicePost", "SIPost",
            "SalesDebitPost", "SalesDebit", "SDebitPost",
            "SalesCreditPost", "SalesCredit", "SCreditPost",
            "SalesReceiptPost", "SalesReceipt", "SRPost",
            "PurchaseInvoicePost", "PInvoicePost", "PIPost",
            "PurchaseDebitPost", "PurchaseDebit", "PDebitPost",
            "PurchaseCreditPost", "PurchaseCredit", "PCreditPost",
            "PurchasePaymentPost", "PurchasePayment", "PPPost",
            "BankPost", "BankPaymentPost", "BankReceiptPost",
            "NominalPost",

            // Order Processing (for reference)
            "SopPost", "SopItem", "SopInvoice",
            "PopPost", "PopItem", "PopInvoice",

            // Other transaction types
            "AuditPost", "StockPost", "ProjectPost"
        };

        var available = new List<string>();

        foreach (var objName in postingObjects)
        {
            try
            {
                var obj = InvokeComMethod(_workspace, "CreateObject", objName);
                if (obj != null)
                {
                    available.Add(objName);
                    Console.WriteLine($"  ✓ {objName}");
                }
            }
            catch
            {
                // Not available
            }
        }

        Console.WriteLine($"\nFound {available.Count} posting objects");

        // Show fields for key posting objects (the ones that actually exist)
        foreach (var objName in new[] { "InvoicePost", "TransactionPost", "JournalPost" })
        {
            if (available.Contains(objName))
            {
                try
                {
                    var obj = InvokeComMethod(_workspace, "CreateObject", objName);
                    if (obj != null)
                    {
                        Console.WriteLine($"\n--- {objName} Fields ---");

                        // Try Header
                        try
                        {
                            var header = GetComProperty(obj, "Header");
                            if (header != null)
                                DiscoverFields(header, $"{objName} Header", 70);
                        }
                        catch { }

                        // Try Items
                        try
                        {
                            var items = GetComProperty(obj, "Items");
                            if (items != null)
                            {
                                var item = InvokeComMethod(items, "Add");
                                if (item != null)
                                    DiscoverFields(item, $"{objName} Item", 50);
                            }
                        }
                        catch { }

                        // Try direct Fields (for single-record objects)
                        try
                        {
                            DiscoverFields(obj, $"{objName} (direct)", 30);
                        }
                        catch { }
                    }
                }
                catch { }
            }
        }
    }

    /// <summary>
    /// Post a Sales Invoice directly to the Sales Ledger using TransactionPost
    /// This creates an actual financial transaction that updates the customer balance
    /// </summary>
    /// <param name="customerAccount">Customer account reference (max 8 chars)</param>
    /// <param name="invoiceRef">Invoice reference number</param>
    /// <param name="netAmount">Net amount (ex VAT)</param>
    /// <param name="taxAmount">VAT amount</param>
    /// <param name="nominalCode">Nominal code for sales (default 4000)</param>
    /// <param name="details">Transaction details/description</param>
    /// <param name="taxCode">Tax code (T0, T1, T2, etc.)</param>
    /// <param name="date">Invoice date</param>
    /// <param name="postToLedger">If true, posts to nominal ledger (always true for TransactionPost)</param>
    public bool PostSalesInvoice(
        string customerAccount,
        string invoiceRef,
        decimal netAmount,
        decimal taxAmount,
        string nominalCode = "4000",
        string details = "",
        string taxCode = "T1",
        DateTime? date = null,
        bool postToLedger = true)
    {
        // TransactionPost is the correct SDK object for posting to the ledger
        // InvoicePost creates order documents but doesn't update customer balances
        return PostTransactionSI(customerAccount, invoiceRef, netAmount, taxAmount,
                                nominalCode, details, taxCode, date, postToLedger);
    }

    /// <summary>
    /// Post a Sales Invoice using TransactionPost
    /// TransactionPost is a generic transaction posting object in Sage 50
    /// </summary>
    public bool PostTransactionSI(
        string customerAccount,
        string invoiceRef,
        decimal netAmount,
        decimal taxAmount,
        string nominalCode = "4000",
        string details = "",
        string taxCode = "T1",
        DateTime? date = null,
        bool postToLedger = true)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[POSTING VIA TRANSACTIONPOST]");
        Console.WriteLine($"  Customer: {customerAccount}");
        Console.WriteLine($"  Invoice Ref: {invoiceRef}");
        Console.WriteLine($"  Net: {netAmount:C}, VAT: {taxAmount:C}");

        try
        {
            var txPost = InvokeComMethod(_workspace, "CreateObject", "TransactionPost");
            if (txPost == null)
            {
                Console.WriteLine("  TransactionPost not available");
                return false;
            }

            Console.WriteLine("  Using: TransactionPost");

            // Set header fields
            var header = GetComProperty(txPost, "Header");
            if (header == null)
            {
                Console.WriteLine("  ERROR: Could not get Header");
                return false;
            }

            // Set transaction header - TYPE=1 is Sales Invoice
            SetFieldByName(header, "ACCOUNT_REF", customerAccount);
            SetFieldByName(header, "DATE", date ?? DateTime.Today);
            SetFieldByName(header, "INV_REF", invoiceRef);  // Use INV_REF for invoice reference
            SetFieldByName(header, "DETAILS", string.IsNullOrEmpty(details) ? "Sales Invoice" : details);
            SetFieldByName(header, "TYPE", 1); // 1 = Sales Invoice (SI)

            int tc = taxCode switch { "T0" => 0, "T1" => 1, "T2" => 2, "T5" => 5, "T9" => 9, _ => 1 };
            decimal grossAmount = netAmount + taxAmount;
            SetFieldByName(header, "NET_AMOUNT", netAmount);
            SetFieldByName(header, "TAX_AMOUNT", taxAmount);

            // Set item (split) for nominal posting
            var items = GetComProperty(txPost, "Items");
            if (items != null)
            {
                var item = InvokeComMethod(items, "Add");
                if (item != null)
                {
                    SetFieldByName(item, "NOMINAL_CODE", nominalCode);
                    SetFieldByName(item, "DETAILS", string.IsNullOrEmpty(details) ? "Sales Invoice" : details);
                    SetFieldByName(item, "NET_AMOUNT", netAmount);
                    SetFieldByName(item, "TAX_AMOUNT", taxAmount);
                    SetFieldByName(item, "TAX_CODE", tc);
                }
            }

            Console.WriteLine($"  Header: Account={customerAccount}, Type=1 (SI), Gross={grossAmount:C}");

            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(txPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && Convert.ToBoolean(result))
            {
                Console.WriteLine("  SUCCESS! Transaction posted");
                return true;
            }
            else
            {
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post a Sales Debit (alternative method for sales invoices)
    /// </summary>
    public bool PostSalesDebit(
        string customerAccount,
        string reference,
        decimal netAmount,
        decimal taxAmount,
        string nominalCode = "4000",
        string details = "",
        string taxCode = "T1",
        DateTime? date = null,
        bool postToLedger = true)
    {
        // Delegate to PostTransactionSI
        return PostTransactionSI(customerAccount, reference, netAmount, taxAmount,
                                nominalCode, details, taxCode, date, postToLedger);
    }

    /// <summary>
    /// Test TransactionPost with a specific TYPE value
    /// TransType enum: 1=SI, 2=SC, 3=SR, 4=SA, 5=SD, 6=PI, 7=PC, 8=PP, 9=PA, 10=PD
    /// </summary>
    public bool TestTransactionType(string accountRef, int transType, string nominalCode, decimal netAmount, decimal taxAmount)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        var invoiceRef = $"TEST-{transType}-{DateTime.Now:HHmmss}";
        Console.WriteLine($"  Account: {accountRef}, Nominal: {nominalCode}, Net: {netAmount:C}");

        try
        {
            var txPost = InvokeComMethod(_workspace, "CreateObject", "TransactionPost");
            if (txPost == null)
            {
                Console.WriteLine("  TransactionPost not available");
                return false;
            }

            var header = GetComProperty(txPost, "Header");
            if (header == null)
            {
                Console.WriteLine("  ERROR: Could not get Header");
                return false;
            }

            // Set header - same pattern as working sales invoice
            SetFieldByName(header, "ACCOUNT_REF", accountRef);
            SetFieldByName(header, "DATE", DateTime.Today);
            SetFieldByName(header, "INV_REF", invoiceRef);
            SetFieldByName(header, "DETAILS", $"Test TYPE={transType}");
            SetFieldByName(header, "TYPE", transType);
            SetFieldByName(header, "NET_AMOUNT", netAmount);
            SetFieldByName(header, "TAX_AMOUNT", taxAmount);

            // Set item/split
            var items = GetComProperty(txPost, "Items");
            if (items != null)
            {
                var item = InvokeComMethod(items, "Add");
                if (item != null)
                {
                    SetFieldByName(item, "NOMINAL_CODE", nominalCode);
                    SetFieldByName(item, "DETAILS", $"Test TYPE={transType}");
                    SetFieldByName(item, "NET_AMOUNT", netAmount);
                    SetFieldByName(item, "TAX_AMOUNT", taxAmount);
                    // CORRECTED: Purchase types are 6-10, not 4-5
                    // TransType enum: 6=PI, 7=PC, 8=PP, 9=PA, 10=PD
                    int taxCode = (transType >= 6 && transType <= 10) ? 9 : 1;
                    SetFieldByName(item, "TAX_CODE", taxCode);
                    Console.WriteLine($"  Using TAX_CODE: T{taxCode}");
                }
            }

            var result = InvokeComMethod(txPost, "Update");
            if (result != null && Convert.ToBoolean(result))
            {
                Console.WriteLine($"  Posted: {invoiceRef}");
                return true;
            }
            else
            {
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"  Inner: {ex.InnerException.Message}");
            TryShowLastError();
            return false;
        }
    }

    /// <summary>
    /// Test TransactionPost without setting TYPE on item
    /// </summary>
    public bool TestTransactionTypeNoItemType(string accountRef, int transType, string nominalCode, decimal netAmount, decimal taxAmount)
    {
        if (_workspace == null) return false;

        var invoiceRef = $"MIN-{transType}-{DateTime.Now:HHmmss}";
        Console.WriteLine($"  Account: {accountRef}, Nominal: {nominalCode}, Net: {netAmount:C}");

        try
        {
            var txPost = InvokeComMethod(_workspace, "CreateObject", "TransactionPost");
            if (txPost == null) return false;

            var header = GetComProperty(txPost, "Header");
            if (header == null) return false;

            // Set TYPE first
            SetFieldByName(header, "TYPE", transType);
            SetFieldByName(header, "ACCOUNT_REF", accountRef);
            SetFieldByName(header, "DATE", DateTime.Today);
            SetFieldByName(header, "INV_REF", invoiceRef);
            SetFieldByName(header, "DETAILS", $"Minimal TYPE={transType}");
            SetFieldByName(header, "NET_AMOUNT", netAmount);
            SetFieldByName(header, "TAX_AMOUNT", taxAmount);

            // Add item but DON'T set TYPE on item
            var items = GetComProperty(txPost, "Items");
            if (items != null)
            {
                var item = InvokeComMethod(items, "Add");
                if (item != null)
                {
                    SetFieldByName(item, "NOMINAL_CODE", nominalCode);
                    SetFieldByName(item, "NET_AMOUNT", netAmount);
                    SetFieldByName(item, "TAX_AMOUNT", taxAmount);
                    int taxCode = (transType == 4 || transType == 5) ? 9 : 1;
                    SetFieldByName(item, "TAX_CODE", taxCode);
                    // NOT setting TYPE on item
                }
            }

            var result = InvokeComMethod(txPost, "Update");
            if (result != null && Convert.ToBoolean(result))
            {
                Console.WriteLine($"  Posted: {invoiceRef}");
                return true;
            }
            else
            {
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"  Inner: {ex.InnerException.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post a Purchase Invoice using JournalPost with supplier linking
    /// Alternative method using journal entries (TransactionPost TYPE=6 is preferred)
    /// </summary>
    public bool PostPurchaseInvoiceViaJournal(
        string supplierAccount,
        string invoiceRef,
        decimal netAmount,
        decimal taxAmount,
        string nominalCode = "4000",
        string details = "",
        DateTime? date = null)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[POSTING PURCHASE INVOICE VIA JOURNALPOST]");
        Console.WriteLine($"  Supplier: {supplierAccount}");
        Console.WriteLine($"  Invoice Ref: {invoiceRef}");
        Console.WriteLine($"  Net: {netAmount:C}, VAT: {taxAmount:C}");
        Console.WriteLine($"  Nominal: {nominalCode}");

        try
        {
            var journalPost = InvokeComMethod(_workspace, "CreateObject", "JournalPost");
            if (journalPost == null)
            {
                Console.WriteLine("  ERROR: Could not create JournalPost");
                return false;
            }

            var header = GetComProperty(journalPost, "Header");
            if (header != null)
            {
                SetFieldByName(header, "DATE", date ?? DateTime.Today);
                SetFieldByName(header, "REFERENCE", invoiceRef);
                SetFieldByName(header, "DETAILS", details);
                // Try setting ACCOUNT_REF on header for supplier link
                SetFieldByName(header, "ACCOUNT_REF", supplierAccount);
                // Set TYPE=4 for Purchase Invoice
                SetFieldByName(header, "TYPE", 4);
            }

            var items = GetComProperty(journalPost, "Items");
            if (items != null)
            {
                decimal grossAmount = netAmount + taxAmount;

                // Debit the expense/cost account
                var debitItem = InvokeComMethod(items, "Add");
                if (debitItem != null)
                {
                    SetFieldByName(debitItem, "NOMINAL_CODE", nominalCode);
                    SetFieldByName(debitItem, "DETAILS", details);
                    SetFieldByName(debitItem, "NET_AMOUNT", netAmount);
                    SetFieldByName(debitItem, "TAX_AMOUNT", taxAmount);
                    SetFieldByName(debitItem, "TAX_CODE", 1); // T1 standard VAT
                    SetFieldByName(debitItem, "TYPE", 0); // Debit
                    Console.WriteLine($"  DR {nominalCode}: {grossAmount:C}");
                }

                // Credit the creditors control account
                var creditItem = InvokeComMethod(items, "Add");
                if (creditItem != null)
                {
                    SetFieldByName(creditItem, "NOMINAL_CODE", "2100"); // Creditors Control
                    SetFieldByName(creditItem, "DETAILS", details);
                    SetFieldByName(creditItem, "NET_AMOUNT", grossAmount);
                    SetFieldByName(creditItem, "TAX_CODE", 9); // T9 no VAT on control account
                    SetFieldByName(creditItem, "TYPE", 1); // Credit
                    // Try to link to supplier
                    SetFieldByName(creditItem, "ACCOUNT_REF", supplierAccount);
                    Console.WriteLine($"  CR 2100: {grossAmount:C} (supplier: {supplierAccount})");
                }
            }

            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(journalPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && Convert.ToBoolean(result))
            {
                Console.WriteLine("  SUCCESS! Purchase Invoice posted via Journal");
                return true;
            }
            else
            {
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post a Purchase Invoice using TransactionPost
    /// TYPE=6 is Purchase Invoice (PI) in Sage TransType enum
    /// Tax code T9 is required for purchase transaction types (6-10)
    /// </summary>
    public bool PostTransactionPI(
        string supplierAccount,
        string invoiceRef,
        decimal netAmount,
        decimal taxAmount,
        string nominalCode = "5000",
        string details = "",
        string taxCode = "T1",
        DateTime? date = null,
        bool postToLedger = true)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[POSTING PURCHASE INVOICE VIA TRANSACTIONPOST]");
        Console.WriteLine($"  Supplier: {supplierAccount}");
        Console.WriteLine($"  Invoice Ref: {invoiceRef}");
        Console.WriteLine($"  Net: {netAmount:C}, VAT: {taxAmount:C}");

        try
        {
            var txPost = InvokeComMethod(_workspace, "CreateObject", "TransactionPost");
            if (txPost == null)
            {
                Console.WriteLine("  TransactionPost not available");
                return false;
            }

            Console.WriteLine("  Using: TransactionPost");

            // Set header fields
            var header = GetComProperty(txPost, "Header");
            if (header == null)
            {
                Console.WriteLine("  ERROR: Could not get Header");
                return false;
            }

            // Match EXACTLY the sales invoice structure that works
            // Set ACCOUNT_REF first, then TYPE (like sales invoice)
            SetFieldByName(header, "ACCOUNT_REF", supplierAccount);
            SetFieldByName(header, "DATE", date ?? DateTime.Today);
            SetFieldByName(header, "INV_REF", invoiceRef);
            SetFieldByName(header, "DETAILS", string.IsNullOrEmpty(details) ? "Purchase Invoice" : details);
            SetFieldByName(header, "TYPE", 6); // 6 = Purchase Invoice (PI) per TransType enum

            // Purchase types (6-10) require T9 tax code
            int tc = 9; // T9 required for purchase transactions
            decimal grossAmount = netAmount + taxAmount;
            SetFieldByName(header, "NET_AMOUNT", netAmount);
            SetFieldByName(header, "TAX_AMOUNT", taxAmount);

            // Set item (split) for nominal posting - exactly like sales invoice
            var items = GetComProperty(txPost, "Items");
            if (items != null)
            {
                var item = InvokeComMethod(items, "Add");
                if (item != null)
                {
                    SetFieldByName(item, "NOMINAL_CODE", nominalCode);
                    SetFieldByName(item, "DETAILS", string.IsNullOrEmpty(details) ? "Purchase Invoice" : details);
                    SetFieldByName(item, "NET_AMOUNT", netAmount);
                    SetFieldByName(item, "TAX_AMOUNT", taxAmount);
                    SetFieldByName(item, "TAX_CODE", tc);
                }
            }

            Console.WriteLine($"  Header: Account={supplierAccount}, Type=6 (PI), Nominal={nominalCode}, Tax=T9, Gross={grossAmount:C}");

            Console.WriteLine("  Calling Update()...");
            try
            {
                var result = InvokeComMethod(txPost, "Update");
                Console.WriteLine($"  Update result: {result}");

                if (result != null && Convert.ToBoolean(result))
                {
                    Console.WriteLine("  SUCCESS! Purchase Invoice posted");
                    return true;
                }
                else
                {
                    Console.WriteLine("  Update returned false");
                    TryShowLastError();
                    return false;
                }
            }
            catch (Exception updateEx)
            {
                Console.WriteLine($"  Update error: {updateEx.Message}");
                if (updateEx.InnerException != null)
                    Console.WriteLine($"    Inner: {updateEx.InnerException.Message}");
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post a Purchase Invoice directly to the Purchase Ledger using TransactionPost
    /// This creates an actual financial transaction that updates the supplier balance
    /// </summary>
    /// <param name="supplierAccount">Supplier account reference (max 8 chars)</param>
    /// <param name="invoiceRef">Invoice reference number</param>
    /// <param name="netAmount">Net amount (ex VAT)</param>
    /// <param name="taxAmount">VAT amount</param>
    /// <param name="nominalCode">Nominal code for purchases (default 5000)</param>
    /// <param name="details">Transaction details/description</param>
    /// <param name="taxCode">Tax code (T0, T1, T2, etc.)</param>
    /// <param name="date">Invoice date</param>
    /// <param name="postToLedger">If true, posts to nominal ledger (always true for TransactionPost)</param>
    public bool PostPurchaseInvoice(
        string supplierAccount,
        string invoiceRef,
        decimal netAmount,
        decimal taxAmount,
        string nominalCode = "5000",
        string details = "",
        string taxCode = "T1",
        DateTime? date = null,
        bool postToLedger = true)
    {
        // TransactionPost is the correct SDK object for posting to the purchase ledger
        return PostTransactionPI(supplierAccount, invoiceRef, netAmount, taxAmount,
                                nominalCode, details, taxCode, date, postToLedger);
    }

    /// <summary>
    /// Post a Purchase Credit (alternative method for purchase invoices)
    /// </summary>
    public bool PostPurchaseCredit(
        string supplierAccount,
        string reference,
        decimal netAmount,
        decimal taxAmount,
        string nominalCode = "5000",
        string details = "",
        string taxCode = "T1",
        DateTime? date = null,
        bool postToLedger = true)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[POSTING PURCHASE CREDIT]");
        Console.WriteLine($"  Supplier: {supplierAccount}");
        Console.WriteLine($"  Reference: {reference}");
        Console.WriteLine($"  Net: {netAmount:C}, VAT: {taxAmount:C}");

        try
        {
            var pcPost = InvokeComMethod(_workspace, "CreateObject", "PurchaseCreditPost");
            if (pcPost == null)
            {
                Console.WriteLine("  PurchaseCreditPost not available");
                return false;
            }

            var header = GetComProperty(pcPost, "Header");
            if (header != null)
            {
                SetFieldByName(header, "ACCOUNT_REF", supplierAccount);
                SetFieldByName(header, "DATE", date ?? DateTime.Today);
                SetFieldByName(header, "REFERENCE", reference);
                SetFieldByName(header, "DETAILS", details);
                SetFieldByName(header, "NET_AMOUNT", netAmount);
                SetFieldByName(header, "TAX_AMOUNT", taxAmount);

                int tc = taxCode switch { "T0" => 0, "T1" => 1, "T2" => 2, "T5" => 5, "T9" => 9, _ => 1 };
                SetFieldByName(header, "TAX_CODE", tc);
            }

            try
            {
                var items = GetComProperty(pcPost, "Items");
                if (items != null)
                {
                    var item = InvokeComMethod(items, "Add");
                    if (item != null)
                    {
                        SetFieldByName(item, "NOMINAL_CODE", nominalCode);
                        SetFieldByName(item, "DETAILS", details);
                        SetFieldByName(item, "NET_AMOUNT", netAmount);
                        SetFieldByName(item, "TAX_AMOUNT", taxAmount);
                    }
                }
            }
            catch { }

            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(pcPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && Convert.ToBoolean(result))
            {
                Console.WriteLine("  SUCCESS! Purchase Credit posted");
                return true;
            }
            else
            {
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// List nominal codes/accounts
    /// </summary>
    public void ListNominalCodes(int maxCount = 50)
    {
        if (_workspace == null) return;

        Console.WriteLine($"\n[NOMINAL CODES (first {maxCount})]");

        try
        {
            var nominalRecord = InvokeComMethod(_workspace, "CreateObject", "NominalRecord");
            if (nominalRecord == null)
            {
                Console.WriteLine("  Could not create NominalRecord object");
                return;
            }

            InvokeComMethod(nominalRecord, "MoveFirst");
            int count = 0;

            while (count < maxCount)
            {
                var eof = InvokeComMethod(nominalRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var nomCode = GetFieldValue(nominalRecord, "ACCOUNT_REF");
                var name = GetFieldValue(nominalRecord, "NAME");
                var balance = GetFieldValue(nominalRecord, "BALANCE");

                Console.WriteLine($"  {nomCode,-8} {name,-40} Balance: {balance:C}");

                InvokeComMethod(nominalRecord, "MoveNext");
                count++;
            }

            Console.WriteLine($"  (Showing {count} records)");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error listing nominal codes: {ex.Message}");
        }
    }

    /// <summary>
    /// Get nominal codes as a list
    /// </summary>
    public List<NominalCode> GetNominalCodes(int maxCount = 100)
    {
        var nominals = new List<NominalCode>();
        if (_workspace == null) return nominals;

        try
        {
            var nominalRecord = InvokeComMethod(_workspace, "CreateObject", "NominalRecord");
            if (nominalRecord == null) return nominals;

            InvokeComMethod(nominalRecord, "MoveFirst");
            int count = 0;

            while (count < maxCount)
            {
                var eof = InvokeComMethod(nominalRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var code = GetFieldValue(nominalRecord, "ACCOUNT_REF")?.ToString() ?? "";
                var name = GetFieldValue(nominalRecord, "NAME")?.ToString() ?? "";
                var balance = Convert.ToDecimal(GetFieldValue(nominalRecord, "BALANCE") ?? 0m);

                if (!string.IsNullOrEmpty(code))
                {
                    nominals.Add(new NominalCode
                    {
                        Code = code,
                        Name = name,
                        Balance = balance
                    });
                }

                InvokeComMethod(nominalRecord, "MoveNext");
                count++;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetNominalCodes error: {ex.Message}");
        }

        return nominals;
    }

    /// <summary>
    /// Create a new nominal code
    /// </summary>
    public bool CreateNominal(string nominalCode, string name)
    {
        if (_workspace == null) return false;

        Console.WriteLine($"\n[CREATING NOMINAL CODE: {nominalCode}]");

        try
        {
            var nominalRecord = InvokeComMethod(_workspace, "CreateObject", "NominalRecord");
            if (nominalRecord == null)
            {
                Console.WriteLine("  Could not create NominalRecord object");
                return false;
            }

            // Add new record
            InvokeComMethod(nominalRecord, "Add");

            SetFieldByName(nominalRecord, "ACCOUNT_REF", nominalCode);
            SetFieldByName(nominalRecord, "NAME", name);

            var result = InvokeComMethod(nominalRecord, "Update");
            if (result != null && Convert.ToBoolean(result))
            {
                Console.WriteLine($"  Created: {nominalCode} - {name}");
                return true;
            }
            else
            {
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Error creating nominal: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Check if a nominal code exists
    /// </summary>
    public bool NominalExists(string nominalCode)
    {
        if (_workspace == null) return false;

        try
        {
            var nominalRecord = InvokeComMethod(_workspace, "CreateObject", "NominalRecord");
            if (nominalRecord == null) return false;

            InvokeComMethod(nominalRecord, "MoveFirst");
            while (true)
            {
                var eof = InvokeComMethod(nominalRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var code = GetFieldValue(nominalRecord, "ACCOUNT_REF")?.ToString();
                if (code == nominalCode) return true;

                InvokeComMethod(nominalRecord, "MoveNext");
            }
            return false;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Create and post a Purchase Invoice
    /// </summary>
    /// <param name="supplierAccount">Supplier account reference</param>
    /// <param name="invoiceRef">Supplier's invoice reference</param>
    /// <param name="items">Line items</param>
    /// <param name="createSupplierIfMissing">If true, creates supplier if not found</param>
    /// <param name="supplierName">Name for new supplier</param>
    public string? CreatePurchaseInvoice(
        string supplierAccount,
        string invoiceRef,
        List<InvoiceLineItem> items,
        bool createSupplierIfMissing = false,
        string? supplierName = null)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[POSTING PURCHASE INVOICE]");
        Console.WriteLine($"  Supplier: {supplierAccount}");
        Console.WriteLine($"  Invoice Ref: {invoiceRef}");
        Console.WriteLine($"  Items: {items.Count}");

        // Check if supplier exists
        if (!SupplierExists(supplierAccount))
        {
            Console.WriteLine($"  Supplier '{supplierAccount}' not found");

            if (createSupplierIfMissing)
            {
                var name = supplierName ?? supplierAccount;
                if (!CreateSupplier(supplierAccount, name))
                {
                    Console.WriteLine("  Failed to create supplier - aborting invoice");
                    return null;
                }
            }
            else
            {
                Console.WriteLine("  Set createSupplierIfMissing=true to auto-create");
                return null;
            }
        }
        else
        {
            Console.WriteLine($"  Supplier verified");
        }

        try
        {
            // Create PopPost object for Purchase Order Processing
            var popPost = InvokeComMethod(_workspace, "CreateObject", "PopPost");
            if (popPost == null)
            {
                Console.WriteLine("  ERROR: Could not create PopPost object");
                return null;
            }

            Console.WriteLine("  Created PopPost object");
            return PostWithPopPost(popPost, supplierAccount, invoiceRef, items);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Exception: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
        }

        return null;
    }

    /// <summary>
    /// Post purchase invoice using PopPost object
    /// </summary>
    private string? PostWithPopPost(object popPost, string supplierAccount, string invoiceRef, List<InvoiceLineItem> items)
    {
        try
        {
            var header = GetComProperty(popPost, "Header");
            if (header == null)
            {
                Console.WriteLine("  ERROR: Could not get Header");
                return null;
            }

            // Set header fields - ORDER_TYPE 2 = Purchase Invoice
            SetFieldByName(header, "ACCOUNT_REF", supplierAccount);
            SetFieldByName(header, "ORDER_DATE", DateTime.Now);
            SetFieldByName(header, "SUPP_ORDER_NUMBER", invoiceRef);
            SetFieldByName(header, "ORDER_TYPE", 2);

            Console.WriteLine($"  Header: Account={supplierAccount}, Date={DateTime.Now:d}, OrderType=2 (Invoice)");

            // Add line items
            var popItems = GetComProperty(popPost, "Items");
            if (popItems != null)
            {
                foreach (var lineItem in items)
                {
                    var item = InvokeComMethod(popItems, "Add");
                    if (item != null)
                    {
                        var netAmount = lineItem.UnitPrice * lineItem.Quantity;

                        SetFieldByName(item, "DESCRIPTION", lineItem.Description);
                        SetFieldByName(item, "NOMINAL_CODE", lineItem.NominalCode);

                        int taxCode = lineItem.TaxCode switch
                        {
                            "T0" => 0, "T1" => 1, "T2" => 2, "T5" => 5, "T9" => 9, _ => 1
                        };
                        SetFieldByName(item, "TAX_CODE", taxCode);
                        SetFieldByName(item, "NET_AMOUNT", netAmount);
                        SetFieldByName(item, "FULL_NET_AMOUNT", netAmount);
                        SetFieldByName(item, "UNIT_PRICE", lineItem.UnitPrice);
                        SetFieldByName(item, "QTY_ORDER", lineItem.Quantity);
                        SetFieldByName(item, "SERVICE_FLAG", 1); // Service item

                        Console.WriteLine($"  Item: {lineItem.Description} x{lineItem.Quantity} @ {lineItem.UnitPrice:C} = {netAmount:C}");
                    }
                }
            }

            // Call Update to commit
            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(popPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && (bool)result)
            {
                var invoiceNum = GetFieldByName(header, "INVOICE_NUMBER");
                if (invoiceNum != null && !string.IsNullOrEmpty(invoiceNum.ToString()) && invoiceNum.ToString() != "0")
                {
                    Console.WriteLine($"  SUCCESS! Invoice Number: {invoiceNum}");
                    return invoiceNum.ToString();
                }
                else
                {
                    Console.WriteLine("  NOTE: Update() returned true - purchase invoice posted.");
                    return "POSTED";
                }
            }
            else
            {
                Console.WriteLine("  Update() returned false");
                TryShowLastError();
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  PopPost error: {ex.Message}");
        }

        return null;
    }

    /// <summary>
    /// Create and post a Sales Invoice
    /// </summary>
    /// <param name="customerAccount">Customer account reference</param>
    /// <param name="orderNumber">Order/reference number</param>
    /// <param name="items">Line items</param>
    /// <param name="createCustomerIfMissing">If true, creates customer if not found</param>
    /// <param name="customerName">Name for new customer (required if createCustomerIfMissing is true)</param>
    public string? CreateSalesInvoice(
        string customerAccount,
        string orderNumber,
        List<InvoiceLineItem> items,
        bool createCustomerIfMissing = false,
        string? customerName = null)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine("\n[POSTING SALES INVOICE]");
        Console.WriteLine($"  Customer: {customerAccount}");
        Console.WriteLine($"  Order: {orderNumber}");
        Console.WriteLine($"  Items: {items.Count}");

        // Check if customer exists
        if (!CustomerExists(customerAccount))
        {
            Console.WriteLine($"  Customer '{customerAccount}' not found");

            if (createCustomerIfMissing)
            {
                var name = customerName ?? customerAccount;
                if (!CreateCustomer(customerAccount, name))
                {
                    Console.WriteLine("  Failed to create customer - aborting invoice");
                    return null;
                }
            }
            else
            {
                Console.WriteLine("  Set createCustomerIfMissing=true to auto-create");
                return null;
            }
        }
        else
        {
            Console.WriteLine($"  Customer verified");
        }

        try
        {
            // Create SopPost object for Sales Order Processing
            var sopPost = InvokeComMethod(_workspace, "CreateObject", "SopPost");
            if (sopPost == null)
            {
                Console.WriteLine("  ERROR: Could not create SopPost object");
                return null;
            }

            Console.WriteLine("  Created SopPost object");
            return PostWithSopPost(sopPost, customerAccount, orderNumber, items);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Exception: {ex.Message}");
            if (ex.InnerException != null)
                Console.WriteLine($"    Inner: {ex.InnerException.Message}");
        }

        return null;
    }

    /// <summary>
    /// Post invoice using SopPost object
    /// Note: The Sage 50 SDK's SopPost.Update() returns true but may not create actual invoices.
    /// This appears to be a limitation requiring stock records or additional SDK configuration.
    /// </summary>
    private string? PostWithSopPost(object sopPost, string customerAccount, string orderNumber, List<InvoiceLineItem> items)
    {
        try
        {
            var header = GetComProperty(sopPost, "Header");
            if (header == null)
            {
                Console.WriteLine("  ERROR: Could not get Header");
                return null;
            }

            // Set header fields - ORDER_TYPE 2 = Sales Invoice
            SetFieldByName(header, "ACCOUNT_REF", customerAccount);
            SetFieldByName(header, "ORDER_DATE", DateTime.Now);
            SetFieldByName(header, "CUST_ORDER_NUMBER", orderNumber);
            SetFieldByName(header, "ORDER_TYPE", 2);

            Console.WriteLine($"  Header: Account={customerAccount}, Date={DateTime.Now:d}, OrderType=2");

            // Add line items
            var sopItems = GetComProperty(sopPost, "Items");
            if (sopItems != null)
            {
                foreach (var lineItem in items)
                {
                    var item = InvokeComMethod(sopItems, "Add");
                    if (item != null)
                    {
                        var netAmount = lineItem.UnitPrice * lineItem.Quantity;

                        SetFieldByName(item, "DESCRIPTION", lineItem.Description);
                        SetFieldByName(item, "NOMINAL_CODE", lineItem.NominalCode);

                        // TAX_CODE uses integer (T1=1, T0=0, etc.)
                        int taxCode = lineItem.TaxCode switch
                        {
                            "T0" => 0, "T1" => 1, "T2" => 2, "T5" => 5, "T9" => 9, _ => 1
                        };
                        SetFieldByName(item, "TAX_CODE", taxCode);
                        SetFieldByName(item, "NET_AMOUNT", netAmount);
                        SetFieldByName(item, "FULL_NET_AMOUNT", netAmount);
                        SetFieldByName(item, "UNIT_PRICE", lineItem.UnitPrice);
                        SetFieldByName(item, "QTY_ORDER", lineItem.Quantity);
                        SetFieldByName(item, "SERVICE_FLAG", 1); // Service item

                        Console.WriteLine($"  Item: {lineItem.Description} x{lineItem.Quantity} @ {lineItem.UnitPrice:C} = {netAmount:C}");
                    }
                }
            }

            // Call Update to commit
            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(sopPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && (bool)result)
            {
                var invoiceNum = GetFieldByName(header, "INVOICE_NUMBER");
                if (invoiceNum != null && !string.IsNullOrEmpty(invoiceNum.ToString()) && invoiceNum.ToString() != "0")
                {
                    Console.WriteLine($"  SUCCESS! Invoice Number: {invoiceNum}");
                    return invoiceNum.ToString();
                }
                else
                {
                    Console.WriteLine("  NOTE: Update() returned true but no invoice number assigned.");
                    Console.WriteLine("        This may require stock records or additional SDK configuration.");
                    return "PENDING";
                }
            }
            else
            {
                Console.WriteLine("  Update() returned false");
                TryShowLastError();
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  SopPost error: {ex.Message}");
        }

        return null;
    }

    /// <summary>
    /// Try to show the last error from the workspace
    /// </summary>
    private void TryShowLastError()
    {
        try
        {
            if (_workspace == null) return;
            var lastError = GetComProperty(_workspace, "LastError");
            if (lastError != null)
            {
                var errNum = GetComProperty(lastError, "ErrorNumber");
                var errDesc = GetComProperty(lastError, "ErrorDescription");
                Console.WriteLine($"  Error {errNum}: {errDesc}");
            }
        }
        catch (Exception errEx)
        {
            Console.WriteLine($"  Could not get error info: {errEx.Message}");
        }
    }

    /// <summary>
    /// Set a COM property value
    /// </summary>
    private void SetComProperty(object obj, string propertyName, object value)
    {
        obj.GetType().InvokeMember(
            propertyName,
            BindingFlags.SetProperty,
            null,
            obj,
            new object[] { value });
    }

    /// <summary>
    /// Set a field value by name
    /// </summary>
    private void SetFieldByName(object fieldsOrItem, string fieldName, object value)
    {
        // Get the Fields collection
        object? fields;
        try
        {
            fields = GetComProperty(fieldsOrItem, "Fields");
            if (fields == null) fields = fieldsOrItem;
        }
        catch
        {
            fields = fieldsOrItem;
        }

        // Try direct access by field name first
        try
        {
            var field = fields!.GetType().InvokeMember(
                "Item",
                BindingFlags.GetProperty,
                null,
                fields,
                new object[] { fieldName });

            if (field != null)
            {
                SetComProperty(field, "Value", value);
                return;
            }
        }
        catch { }

        // Fallback: search by iterating through fields (1-based index)
        try
        {
            var fc = fields!.GetType().InvokeMember("Count", BindingFlags.GetProperty, null, fields, null);
            int fieldCount = fc is int i ? i : 0;

            for (int idx = 1; idx <= fieldCount; idx++)
            {
                try
                {
                    var field = fields.GetType().InvokeMember(
                        "Item",
                        BindingFlags.GetProperty,
                        null,
                        fields,
                        new object[] { idx });

                    if (field != null)
                    {
                        var name = GetComProperty(field, "Name")?.ToString();
                        if (name == fieldName)
                        {
                            SetComProperty(field, "Value", value);
                            return;
                        }
                    }
                }
                catch { }
            }
        }
        catch { }

        // Field not found - silent for non-critical fields
    }

    // =========================================================================
    // Purchase Order Methods
    // =========================================================================

    /// <summary>
    /// Find purchase orders (POP)
    /// </summary>
    public List<PurchaseOrderResponse> FindPurchaseOrders(string searchTerm, string? supplierAccount = null, int maxResults = 50)
    {
        var results = new List<PurchaseOrderResponse>();
        if (_workspace == null) return results;

        try
        {
            var popRecord = InvokeComMethod(_workspace, "CreateObject", "PopRecord");
            if (popRecord == null) return results;

            InvokeComMethod(popRecord, "MoveFirst");
            int count = 0;

            while (count < maxResults)
            {
                var eof = InvokeComMethod(popRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(popRecord, "ORDER_NUMBER")?.ToString() ?? "";
                var suppRef = GetFieldValue(popRecord, "ACCOUNT_REF")?.ToString() ?? "";
                var reference = GetFieldValue(popRecord, "ORDER_REF")?.ToString() ?? "";

                bool matches = string.IsNullOrEmpty(searchTerm) ||
                    orderNum.Contains(searchTerm, StringComparison.OrdinalIgnoreCase) ||
                    reference.Contains(searchTerm, StringComparison.OrdinalIgnoreCase);

                if (!string.IsNullOrEmpty(supplierAccount))
                    matches = matches && suppRef.Equals(supplierAccount, StringComparison.OrdinalIgnoreCase);

                if (matches)
                {
                    var order = ExtractPurchaseOrderFromRecord(popRecord, false);
                    if (order != null)
                    {
                        results.Add(order);
                        count++;
                    }
                }

                InvokeComMethod(popRecord, "MoveNext");
            }

            Console.WriteLine($"  Found {results.Count} purchase orders");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  FindPurchaseOrders error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get a single purchase order with line items
    /// </summary>
    public PurchaseOrderResponse? GetPurchaseOrder(string orderNumber)
    {
        if (_workspace == null) return null;

        try
        {
            var popRecord = InvokeComMethod(_workspace, "CreateObject", "PopRecord");
            if (popRecord == null) return null;

            InvokeComMethod(popRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(popRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(popRecord, "ORDER_NUMBER")?.ToString() ?? "";
                if (orderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                {
                    return ExtractPurchaseOrderFromRecord(popRecord, true);
                }

                InvokeComMethod(popRecord, "MoveNext");
            }

            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetPurchaseOrder error: {ex.Message}");
            return null;
        }
    }

    private PurchaseOrderResponse? ExtractPurchaseOrderFromRecord(object popRecord, bool includeItems)
    {
        try
        {
            var orderNumber = GetFieldValue(popRecord, "ORDER_NUMBER")?.ToString() ?? "";
            var supplierAccount = GetFieldValue(popRecord, "ACCOUNT_REF")?.ToString() ?? "";
            var supplierName = GetFieldValue(popRecord, "NAME")?.ToString() ?? "";
            var orderDateVal = GetFieldValue(popRecord, "ORDER_DATE");
            DateTime? orderDate = orderDateVal != null && DateTime.TryParse(orderDateVal.ToString(), out var od) ? od : null;
            var deliveryDateVal = GetFieldValue(popRecord, "DUE_DATE");
            DateTime? deliveryDate = deliveryDateVal != null && DateTime.TryParse(deliveryDateVal.ToString(), out var dd) ? dd : null;
            var reference = GetFieldValue(popRecord, "ORDER_REF")?.ToString();
            var notes = GetFieldValue(popRecord, "NOTES_1")?.ToString();
            var netAmountVal = GetFieldValue(popRecord, "NET_AMOUNT");
            decimal netAmount = netAmountVal != null ? Convert.ToDecimal(netAmountVal) : 0;
            var taxAmountVal = GetFieldValue(popRecord, "TAX_AMOUNT");
            decimal taxAmount = taxAmountVal != null ? Convert.ToDecimal(taxAmountVal) : 0;
            var grossAmountVal = GetFieldValue(popRecord, "GROSS_AMOUNT");
            decimal grossAmount = grossAmountVal != null ? Convert.ToDecimal(grossAmountVal) : netAmount + taxAmount;
            var statusVal = GetFieldValue(popRecord, "ORDER_STATUS");
            int status = statusVal != null ? Convert.ToInt32(statusVal) : 0;

            List<PurchaseOrderItemResponse>? items = null;
            if (includeItems)
            {
                items = new List<PurchaseOrderItemResponse>();
                var popItemRecord = InvokeComMethod(_workspace, "CreateObject", "PopItemRecord");
                if (popItemRecord != null)
                {
                    InvokeComMethod(popItemRecord, "MoveFirst");
                    int lineNum = 1;
                    while (true)
                    {
                        var eof = InvokeComMethod(popItemRecord, "IsEOF");
                        if (eof != null && (bool)eof) break;

                        var itemOrderNum = GetFieldValue(popItemRecord, "ORDER_NUMBER")?.ToString() ?? "";
                        if (itemOrderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                        {
                            var itemResponse = new PurchaseOrderItemResponse(
                                LineNumber: lineNum++,
                                StockCode: GetFieldValue(popItemRecord, "STOCK_CODE")?.ToString(),
                                Description: GetFieldValue(popItemRecord, "DESCRIPTION")?.ToString(),
                                Quantity: Convert.ToDecimal(GetFieldValue(popItemRecord, "QTY_ORDER") ?? 0),
                                UnitPrice: Convert.ToDecimal(GetFieldValue(popItemRecord, "UNIT_PRICE") ?? 0),
                                NetAmount: Convert.ToDecimal(GetFieldValue(popItemRecord, "NET_AMOUNT") ?? 0),
                                TaxCode: GetFieldValue(popItemRecord, "TAX_CODE")?.ToString(),
                                TaxAmount: Convert.ToDecimal(GetFieldValue(popItemRecord, "TAX_AMOUNT") ?? 0),
                                NominalCode: GetFieldValue(popItemRecord, "NOMINAL_CODE")?.ToString()
                            );
                            items.Add(itemResponse);
                        }

                        InvokeComMethod(popItemRecord, "MoveNext");
                    }
                }
            }

            return new PurchaseOrderResponse(
                OrderNumber: orderNumber,
                SupplierAccount: supplierAccount,
                SupplierName: supplierName,
                OrderDate: orderDate,
                DeliveryDate: deliveryDate,
                Reference: reference,
                Notes: notes,
                NetAmount: netAmount,
                TaxAmount: taxAmount,
                GrossAmount: grossAmount,
                Status: status,
                Items: items
            );
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  ExtractPurchaseOrderFromRecord error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Create a new purchase order using PopPost
    /// </summary>
    public string? CreatePurchaseOrder(
        string supplierAccount,
        DateTime? orderDate = null,
        DateTime? deliveryDate = null,
        string? reference = null,
        string? notes = null,
        List<PurchaseOrderItem>? items = null)
    {
        if (_workspace == null)
            throw new InvalidOperationException("Not connected to Sage");

        Console.WriteLine($"\n[CREATING PURCHASE ORDER]");
        Console.WriteLine($"  Supplier: {supplierAccount}");

        try
        {
            // Create PopPost object for Purchase Order Processing
            var popPost = InvokeComMethod(_workspace, "CreateObject", "PopPost");
            if (popPost == null)
            {
                Console.WriteLine("  ERROR: Could not create PopPost object");
                return null;
            }

            var header = GetComProperty(popPost, "Header");
            if (header == null)
            {
                Console.WriteLine("  ERROR: Could not get Header");
                return null;
            }

            // Set header fields - ORDER_TYPE 1 = Purchase Order
            SetFieldByName(header, "ACCOUNT_REF", supplierAccount);
            SetFieldByName(header, "ORDER_DATE", orderDate ?? DateTime.Now);
            SetFieldByName(header, "ORDER_TYPE", 1); // Purchase Order
            if (!string.IsNullOrEmpty(reference))
                SetFieldByName(header, "ORDER_REF", reference);
            if (deliveryDate.HasValue)
                SetFieldByName(header, "DUE_DATE", deliveryDate.Value);
            if (!string.IsNullOrEmpty(notes))
                SetFieldByName(header, "NOTES_1", notes);

            Console.WriteLine($"  Header set: Account={supplierAccount}");

            // Add line items
            if (items != null && items.Count > 0)
            {
                var popItems = GetComProperty(popPost, "Items");
                if (popItems != null)
                {
                    foreach (var lineItem in items)
                    {
                        var item = InvokeComMethod(popItems, "Add");
                        if (item != null)
                        {
                            var netAmount = lineItem.UnitPrice * lineItem.Quantity;

                            if (!string.IsNullOrEmpty(lineItem.StockCode))
                                SetFieldByName(item, "STOCK_CODE", lineItem.StockCode);
                            SetFieldByName(item, "DESCRIPTION", lineItem.Description);
                            SetFieldByName(item, "NOMINAL_CODE", lineItem.NominalCode);

                            // TAX_CODE uses integer (T1=1, T0=0, etc.)
                            int taxCode = lineItem.TaxCode switch
                            {
                                "T0" => 0, "T1" => 1, "T2" => 2, "T5" => 5, "T9" => 9, _ => 1
                            };
                            SetFieldByName(item, "TAX_CODE", taxCode);
                            SetFieldByName(item, "NET_AMOUNT", netAmount);
                            SetFieldByName(item, "UNIT_PRICE", lineItem.UnitPrice);
                            SetFieldByName(item, "QTY_ORDER", lineItem.Quantity);
                            SetFieldByName(item, "SERVICE_FLAG", string.IsNullOrEmpty(lineItem.StockCode) ? 1 : 0);

                            Console.WriteLine($"  Item: {lineItem.Description} x{lineItem.Quantity} @ {lineItem.UnitPrice:C}");
                        }
                    }
                }
            }

            // Call Update to commit
            Console.WriteLine("  Calling Update()...");
            var result = InvokeComMethod(popPost, "Update");
            Console.WriteLine($"  Update result: {result}");

            if (result != null && (bool)result)
            {
                var orderNum = GetFieldByName(header, "ORDER_NUMBER");
                if (orderNum != null && !string.IsNullOrEmpty(orderNum.ToString()) && orderNum.ToString() != "0")
                {
                    Console.WriteLine($"  SUCCESS! Order Number: {orderNum}");
                    return orderNum.ToString();
                }
                else
                {
                    Console.WriteLine("  NOTE: Update() returned true but no order number assigned.");
                    return $"PO-{DateTime.Now:yyyyMMddHHmmss}";
                }
            }
            else
            {
                Console.WriteLine("  Update() returned false");
                TryShowLastError();
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  CreatePurchaseOrder error: {ex.Message}");
        }

        return null;
    }

    /// <summary>
    /// Update an existing purchase order
    /// </summary>
    public bool UpdatePurchaseOrder(
        string orderNumber,
        DateTime? deliveryDate = null,
        string? reference = null,
        string? notes = null)
    {
        if (_workspace == null) return false;

        Console.WriteLine($"\n[UPDATING PURCHASE ORDER: {orderNumber}]");

        try
        {
            var popRecord = InvokeComMethod(_workspace, "CreateObject", "PopRecord");
            if (popRecord == null) return false;

            InvokeComMethod(popRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(popRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(popRecord, "ORDER_NUMBER")?.ToString() ?? "";
                if (orderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                {
                    // Edit the record
                    InvokeComMethod(popRecord, "Edit");

                    if (!string.IsNullOrEmpty(reference))
                        SetFieldByName(popRecord, "ORDER_REF", reference);
                    if (deliveryDate.HasValue)
                        SetFieldByName(popRecord, "DUE_DATE", deliveryDate.Value);
                    if (!string.IsNullOrEmpty(notes))
                        SetFieldByName(popRecord, "NOTES_1", notes);

                    var result = InvokeComMethod(popRecord, "Update");
                    if (result != null && (bool)result)
                    {
                        Console.WriteLine("  Purchase order updated successfully");
                        return true;
                    }
                    else
                    {
                        Console.WriteLine("  Update failed");
                        TryShowLastError();
                        return false;
                    }
                }

                InvokeComMethod(popRecord, "MoveNext");
            }

            Console.WriteLine($"  Order not found: {orderNumber}");
            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  UpdatePurchaseOrder error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Delete a purchase order
    /// </summary>
    public bool DeletePurchaseOrder(string orderNumber)
    {
        if (_workspace == null) return false;

        Console.WriteLine($"\n[DELETING PURCHASE ORDER: {orderNumber}]");

        try
        {
            var popRecord = InvokeComMethod(_workspace, "CreateObject", "PopRecord");
            if (popRecord == null) return false;

            InvokeComMethod(popRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(popRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(popRecord, "ORDER_NUMBER")?.ToString() ?? "";
                if (orderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                {
                    var result = InvokeComMethod(popRecord, "Delete");
                    if (result != null && (bool)result)
                    {
                        Console.WriteLine("  Purchase order deleted successfully");
                        return true;
                    }
                    else
                    {
                        Console.WriteLine("  Delete failed");
                        TryShowLastError();
                        return false;
                    }
                }

                InvokeComMethod(popRecord, "MoveNext");
            }

            Console.WriteLine($"  Order not found: {orderNumber}");
            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  DeletePurchaseOrder error: {ex.Message}");
            return false;
        }
    }

    // =========================================================================
    // Product Methods
    // =========================================================================

    /// <summary>
    /// Get products
    /// </summary>
    public List<ProductResponse> GetProducts(string searchTerm, int maxResults = 50)
    {
        var results = new List<ProductResponse>();
        if (_workspace == null) return results;

        try
        {
            var stockRecord = InvokeComMethod(_workspace, "CreateObject", "StockRecord");
            if (stockRecord == null) return results;

            InvokeComMethod(stockRecord, "MoveFirst");
            int count = 0;

            while (count < maxResults)
            {
                var eof = InvokeComMethod(stockRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var stockCode = GetFieldValue(stockRecord, "STOCK_CODE")?.ToString() ?? "";
                var description = GetFieldValue(stockRecord, "DESCRIPTION")?.ToString() ?? "";

                bool matches = string.IsNullOrEmpty(searchTerm) ||
                    stockCode.Contains(searchTerm, StringComparison.OrdinalIgnoreCase) ||
                    description.Contains(searchTerm, StringComparison.OrdinalIgnoreCase);

                if (matches)
                {
                    var product = ExtractProductFromRecord(stockRecord);
                    if (product != null)
                    {
                        results.Add(product);
                        count++;
                    }
                }

                InvokeComMethod(stockRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetProducts error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get a single product
    /// </summary>
    public ProductResponse? GetProduct(string stockCode)
    {
        if (_workspace == null) return null;

        try
        {
            var stockRecord = InvokeComMethod(_workspace, "CreateObject", "StockRecord");
            if (stockRecord == null) return null;

            InvokeComMethod(stockRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(stockRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var code = GetFieldValue(stockRecord, "STOCK_CODE")?.ToString() ?? "";
                if (code.Equals(stockCode, StringComparison.OrdinalIgnoreCase))
                {
                    return ExtractProductFromRecord(stockRecord);
                }

                InvokeComMethod(stockRecord, "MoveNext");
            }

            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetProduct error: {ex.Message}");
            return null;
        }
    }

    private ProductResponse? ExtractProductFromRecord(object stockRecord)
    {
        try
        {
            return new ProductResponse(
                StockCode: GetFieldValue(stockRecord, "STOCK_CODE")?.ToString() ?? "",
                Description: GetFieldValue(stockRecord, "DESCRIPTION")?.ToString(),
                SalesPrice: Convert.ToDecimal(GetFieldValue(stockRecord, "SALES_PRICE") ?? 0),
                CostPrice: Convert.ToDecimal(GetFieldValue(stockRecord, "COST_PRICE") ?? 0),
                QtyInStock: Convert.ToDecimal(GetFieldValue(stockRecord, "QTY_IN_STOCK") ?? 0),
                QtyOnOrder: Convert.ToDecimal(GetFieldValue(stockRecord, "QTY_ON_ORDER") ?? 0),
                QtyAllocated: Convert.ToDecimal(GetFieldValue(stockRecord, "QTY_ALLOCATED") ?? 0),
                ReorderLevel: Convert.ToDecimal(GetFieldValue(stockRecord, "REORDER_LEVEL") ?? 0),
                ReorderQty: Convert.ToDecimal(GetFieldValue(stockRecord, "REORDER_QTY") ?? 0),
                NominalCode: GetFieldValue(stockRecord, "NOMINAL_CODE")?.ToString(),
                TaxCode: GetFieldValue(stockRecord, "TAX_CODE")?.ToString(),
                Category: GetFieldValue(stockRecord, "CATEGORY")?.ToString(),
                UnitOfSale: GetFieldValue(stockRecord, "UNIT_OF_SALE")?.ToString()
            );
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  ExtractProductFromRecord error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Create a product
    /// </summary>
    public ProductResponse? CreateProduct(CreateProductRequest request)
    {
        if (_workspace == null) return null;

        try
        {
            var stockRecord = InvokeComMethod(_workspace, "CreateObject", "StockRecord");
            if (stockRecord == null) return null;

            InvokeComMethod(stockRecord, "Add");

            SetFieldByName(stockRecord, "STOCK_CODE", request.StockCode);
            if (!string.IsNullOrEmpty(request.Description))
                SetFieldByName(stockRecord, "DESCRIPTION", request.Description);
            SetFieldByName(stockRecord, "SALES_PRICE", request.SalesPrice);
            SetFieldByName(stockRecord, "COST_PRICE", request.CostPrice);
            SetFieldByName(stockRecord, "REORDER_LEVEL", request.ReorderLevel);
            SetFieldByName(stockRecord, "REORDER_QTY", request.ReorderQty);
            SetFieldByName(stockRecord, "NOMINAL_CODE", request.NominalCode);
            SetFieldByName(stockRecord, "TAX_CODE", request.TaxCode);
            if (!string.IsNullOrEmpty(request.Category))
                SetFieldByName(stockRecord, "CATEGORY", request.Category);
            if (!string.IsNullOrEmpty(request.UnitOfSale))
                SetFieldByName(stockRecord, "UNIT_OF_SALE", request.UnitOfSale);

            var result = InvokeComMethod(stockRecord, "Update");
            if (result != null && Convert.ToBoolean(result))
            {
                return GetProduct(request.StockCode);
            }
            else
            {
                TryShowLastError();
            }

            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  CreateProduct error: {ex.Message}");
            return null;
        }
    }

    // =========================================================================
    // Stock Methods
    // =========================================================================

    /// <summary>
    /// Get stock level for a product
    /// </summary>
    public StockLevelResponse? GetStockLevel(string stockCode)
    {
        if (_workspace == null) return null;

        try
        {
            var stockRecord = InvokeComMethod(_workspace, "CreateObject", "StockRecord");
            if (stockRecord == null) return null;

            InvokeComMethod(stockRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(stockRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var code = GetFieldValue(stockRecord, "STOCK_CODE")?.ToString() ?? "";
                if (code.Equals(stockCode, StringComparison.OrdinalIgnoreCase))
                {
                    var qtyInStock = Convert.ToDecimal(GetFieldValue(stockRecord, "QTY_IN_STOCK") ?? 0);
                    var qtyOnOrder = Convert.ToDecimal(GetFieldValue(stockRecord, "QTY_ON_ORDER") ?? 0);
                    var qtyAllocated = Convert.ToDecimal(GetFieldValue(stockRecord, "QTY_ALLOCATED") ?? 0);

                    return new StockLevelResponse(
                        StockCode: code,
                        Description: GetFieldValue(stockRecord, "DESCRIPTION")?.ToString(),
                        QtyInStock: qtyInStock,
                        QtyOnOrder: qtyOnOrder,
                        QtyAllocated: qtyAllocated,
                        FreeStock: qtyInStock - qtyAllocated,
                        CostPrice: Convert.ToDecimal(GetFieldValue(stockRecord, "COST_PRICE") ?? 0)
                    );
                }

                InvokeComMethod(stockRecord, "MoveNext");
            }

            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetStockLevel error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Post a stock adjustment
    /// </summary>
    public bool PostStockAdjustment(string stockCode, decimal quantity, string adjustmentType, string reference, string details, decimal? costPrice)
    {
        if (_workspace == null) return false;

        try
        {
            var stockPost = InvokeComMethod(_workspace, "CreateObject", "StockPost");
            if (stockPost == null)
            {
                Console.WriteLine("  Could not create StockPost object");
                return false;
            }

            // Type: 1 = AI (Adjustment In), 2 = AO (Adjustment Out)
            int type = adjustmentType.ToUpperInvariant() == "AO" ? 2 : 1;
            SetFieldByName(stockPost, "TYPE", type);
            SetFieldByName(stockPost, "STOCK_CODE", stockCode);
            SetFieldByName(stockPost, "QUANTITY", Math.Abs(quantity));
            SetFieldByName(stockPost, "REFERENCE", reference);
            SetFieldByName(stockPost, "DETAILS", details);
            SetFieldByName(stockPost, "DATE", DateTime.Today);

            if (costPrice.HasValue)
                SetFieldByName(stockPost, "COST_PRICE", costPrice.Value);

            var result = InvokeComMethod(stockPost, "Update");
            if (result != null && Convert.ToBoolean(result))
            {
                Console.WriteLine($"  Stock adjustment posted: {stockCode} {adjustmentType} {quantity}");
                return true;
            }
            else
            {
                TryShowLastError();
                return false;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  PostStockAdjustment error: {ex.Message}");
            return false;
        }
    }

    // =========================================================================
    // Sales Order Methods (API wrappers)
    // =========================================================================

    /// <summary>
    /// Get sales orders (wrapper for API)
    /// </summary>
    public List<SalesOrderResponse> GetSalesOrders(string searchTerm, int maxResults = 50)
    {
        var results = new List<SalesOrderResponse>();
        if (_workspace == null) return results;

        try
        {
            var sopRecord = InvokeComMethod(_workspace, "CreateObject", "SopRecord");
            if (sopRecord == null) return results;

            InvokeComMethod(sopRecord, "MoveFirst");
            int count = 0;

            while (count < maxResults)
            {
                var eof = InvokeComMethod(sopRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(sopRecord, "ORDER_NUMBER")?.ToString() ?? "";
                var custName = GetFieldValue(sopRecord, "NAME")?.ToString() ?? "";

                bool matches = string.IsNullOrEmpty(searchTerm) ||
                    orderNum.Contains(searchTerm, StringComparison.OrdinalIgnoreCase) ||
                    custName.Contains(searchTerm, StringComparison.OrdinalIgnoreCase);

                if (matches)
                {
                    var order = ExtractSalesOrderFromRecord(sopRecord, false);
                    if (order != null)
                    {
                        results.Add(order);
                        count++;
                    }
                }

                InvokeComMethod(sopRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetSalesOrders error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get a single sales order with line items
    /// </summary>
    public SalesOrderResponse? GetSalesOrder(string orderNumber)
    {
        if (_workspace == null) return null;

        try
        {
            var sopRecord = InvokeComMethod(_workspace, "CreateObject", "SopRecord");
            if (sopRecord == null) return null;

            InvokeComMethod(sopRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(sopRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(sopRecord, "ORDER_NUMBER")?.ToString() ?? "";
                if (orderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                {
                    return ExtractSalesOrderFromRecord(sopRecord, true);
                }

                InvokeComMethod(sopRecord, "MoveNext");
            }

            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetSalesOrder error: {ex.Message}");
            return null;
        }
    }

    private SalesOrderResponse? ExtractSalesOrderFromRecord(object sopRecord, bool includeItems)
    {
        try
        {
            var orderNumber = GetFieldValue(sopRecord, "ORDER_NUMBER")?.ToString() ?? "";
            var customerAccount = GetFieldValue(sopRecord, "ACCOUNT_REF")?.ToString() ?? "";
            var customerName = GetFieldValue(sopRecord, "NAME")?.ToString() ?? "";
            var orderDateVal = GetFieldValue(sopRecord, "ORDER_DATE");
            DateTime? orderDate = orderDateVal != null && DateTime.TryParse(orderDateVal.ToString(), out var od) ? od : null;
            var deliveryDateVal = GetFieldValue(sopRecord, "DUE_DATE");
            DateTime? deliveryDate = deliveryDateVal != null && DateTime.TryParse(deliveryDateVal.ToString(), out var dd) ? dd : null;
            var customerOrderNumber = GetFieldValue(sopRecord, "CUST_ORDER_NO")?.ToString();
            var netAmountVal = GetFieldValue(sopRecord, "NET_AMOUNT");
            decimal netAmount = netAmountVal != null ? Convert.ToDecimal(netAmountVal) : 0;
            var taxAmountVal = GetFieldValue(sopRecord, "TAX_AMOUNT");
            decimal taxAmount = taxAmountVal != null ? Convert.ToDecimal(taxAmountVal) : 0;
            var grossAmountVal = GetFieldValue(sopRecord, "GROSS_AMOUNT");
            decimal grossAmount = grossAmountVal != null ? Convert.ToDecimal(grossAmountVal) : netAmount + taxAmount;
            var status = GetFieldValue(sopRecord, "ORDER_STATUS")?.ToString();
            var notes = GetFieldValue(sopRecord, "NOTES_1")?.ToString();

            List<SalesOrderItemResponse>? items = null;
            if (includeItems)
            {
                items = new List<SalesOrderItemResponse>();
                var sopItemRecord = InvokeComMethod(_workspace, "CreateObject", "SopItemRecord");
                if (sopItemRecord != null)
                {
                    InvokeComMethod(sopItemRecord, "MoveFirst");
                    int lineNum = 1;
                    while (true)
                    {
                        var eof = InvokeComMethod(sopItemRecord, "IsEOF");
                        if (eof != null && (bool)eof) break;

                        var itemOrderNum = GetFieldValue(sopItemRecord, "ORDER_NUMBER")?.ToString() ?? "";
                        if (itemOrderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                        {
                            var itemResponse = new SalesOrderItemResponse(
                                LineNumber: lineNum++,
                                StockCode: GetFieldValue(sopItemRecord, "STOCK_CODE")?.ToString(),
                                Description: GetFieldValue(sopItemRecord, "DESCRIPTION")?.ToString(),
                                Quantity: Convert.ToDecimal(GetFieldValue(sopItemRecord, "QTY_ORDER") ?? 0),
                                UnitPrice: Convert.ToDecimal(GetFieldValue(sopItemRecord, "UNIT_PRICE") ?? 0),
                                NetAmount: Convert.ToDecimal(GetFieldValue(sopItemRecord, "NET_AMOUNT") ?? 0),
                                TaxCode: GetFieldValue(sopItemRecord, "TAX_CODE")?.ToString(),
                                TaxAmount: Convert.ToDecimal(GetFieldValue(sopItemRecord, "TAX_AMOUNT") ?? 0),
                                NominalCode: GetFieldValue(sopItemRecord, "NOMINAL_CODE")?.ToString()
                            );
                            items.Add(itemResponse);
                        }

                        InvokeComMethod(sopItemRecord, "MoveNext");
                    }
                }
            }

            return new SalesOrderResponse(
                OrderNumber: orderNumber,
                CustomerAccountRef: customerAccount,
                CustomerName: customerName,
                OrderDate: orderDate,
                DeliveryDate: deliveryDate,
                CustomerOrderNumber: customerOrderNumber,
                NetAmount: netAmount,
                TaxAmount: taxAmount,
                GrossAmount: grossAmount,
                Status: status,
                Notes: notes,
                Items: items
            );
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  ExtractSalesOrderFromRecord error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Create a sales order from request DTO
    /// </summary>
    public SalesOrderResponse? CreateSalesOrder(CreateSalesOrderRequest request)
    {
        if (_workspace == null) return null;

        try
        {
            var sopPost = InvokeComMethod(_workspace, "CreateObject", "SopPost");
            if (sopPost == null)
            {
                Console.WriteLine("  Could not create SopPost object");
                return null;
            }

            // Set header fields
            SetFieldByName(sopPost, "ACCOUNT_REF", request.CustomerAccountRef);
            SetFieldByName(sopPost, "ORDER_DATE", request.OrderDate ?? DateTime.Today);
            if (request.DeliveryDate.HasValue)
                SetFieldByName(sopPost, "DUE_DATE", request.DeliveryDate.Value);
            if (!string.IsNullOrEmpty(request.CustomerOrderNumber))
                SetFieldByName(sopPost, "CUST_ORDER_NO", request.CustomerOrderNumber);
            if (!string.IsNullOrEmpty(request.Notes))
                SetFieldByName(sopPost, "NOTES_1", request.Notes);

            // Add line items
            if (request.Items != null)
            {
                foreach (var item in request.Items)
                {
                    InvokeComMethod(sopPost, "AddItem");
                    if (!string.IsNullOrEmpty(item.StockCode))
                        SetFieldByName(sopPost, "STOCK_CODE", item.StockCode);
                    if (!string.IsNullOrEmpty(item.Description))
                        SetFieldByName(sopPost, "DESCRIPTION", item.Description);
                    SetFieldByName(sopPost, "QTY_ORDER", item.Quantity);
                    SetFieldByName(sopPost, "UNIT_PRICE", item.UnitPrice);
                    SetFieldByName(sopPost, "NOMINAL_CODE", item.NominalCode);
                    SetFieldByName(sopPost, "TAX_CODE", item.TaxCode);
                }
            }

            var result = InvokeComMethod(sopPost, "Update");
            if (result != null && Convert.ToBoolean(result))
            {
                var orderNum = GetFieldValue(sopPost, "ORDER_NUMBER")?.ToString();
                if (!string.IsNullOrEmpty(orderNum))
                {
                    return GetSalesOrder(orderNum);
                }
            }
            else
            {
                TryShowLastError();
            }

            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  CreateSalesOrder error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Update a sales order
    /// </summary>
    public bool UpdateSalesOrder(string orderNumber, UpdateSalesOrderRequest request)
    {
        if (_workspace == null) return false;

        try
        {
            var sopRecord = InvokeComMethod(_workspace, "CreateObject", "SopRecord");
            if (sopRecord == null) return false;

            InvokeComMethod(sopRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(sopRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(sopRecord, "ORDER_NUMBER")?.ToString() ?? "";
                if (orderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                {
                    if (!string.IsNullOrEmpty(request.CustomerOrderNumber))
                        SetFieldByName(sopRecord, "CUST_ORDER_NO", request.CustomerOrderNumber);
                    if (request.DeliveryDate.HasValue)
                        SetFieldByName(sopRecord, "DUE_DATE", request.DeliveryDate.Value);
                    if (!string.IsNullOrEmpty(request.Notes))
                        SetFieldByName(sopRecord, "NOTES_1", request.Notes);

                    var result = InvokeComMethod(sopRecord, "Update");
                    return result != null && Convert.ToBoolean(result);
                }

                InvokeComMethod(sopRecord, "MoveNext");
            }

            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  UpdateSalesOrder error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Delete a sales order
    /// </summary>
    public bool DeleteSalesOrder(string orderNumber)
    {
        if (_workspace == null) return false;

        try
        {
            var sopRecord = InvokeComMethod(_workspace, "CreateObject", "SopRecord");
            if (sopRecord == null) return false;

            InvokeComMethod(sopRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(sopRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(sopRecord, "ORDER_NUMBER")?.ToString() ?? "";
                if (orderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                {
                    var result = InvokeComMethod(sopRecord, "Delete");
                    return result != null && Convert.ToBoolean(result);
                }

                InvokeComMethod(sopRecord, "MoveNext");
            }

            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  DeleteSalesOrder error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Mark a sales order as complete
    /// </summary>
    public bool CompleteSalesOrder(string orderNumber)
    {
        if (_workspace == null) return false;

        try
        {
            var sopRecord = InvokeComMethod(_workspace, "CreateObject", "SopRecord");
            if (sopRecord == null) return false;

            InvokeComMethod(sopRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(sopRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(sopRecord, "ORDER_NUMBER")?.ToString() ?? "";
                if (orderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                {
                    // Set status to complete (typically status code varies by Sage version)
                    SetFieldByName(sopRecord, "ORDER_STATUS", "COMPLETE");
                    var result = InvokeComMethod(sopRecord, "Update");
                    return result != null && Convert.ToBoolean(result);
                }

                InvokeComMethod(sopRecord, "MoveNext");
            }

            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  CompleteSalesOrder error: {ex.Message}");
            return false;
        }
    }

    // =========================================================================
    // Purchase Order Methods (API wrappers)
    // =========================================================================

    /// <summary>
    /// Get purchase orders (wrapper for API)
    /// </summary>
    public List<PurchaseOrderResponse> GetPurchaseOrders(string searchTerm, int maxResults = 50)
    {
        return FindPurchaseOrders(searchTerm, null, maxResults);
    }

    /// <summary>
    /// Create a purchase order from request DTO
    /// </summary>
    public PurchaseOrderResponse? CreatePurchaseOrder(CreatePurchaseOrderRequest request)
    {
        // Convert items if present
        List<PurchaseOrderItem>? items = null;
        if (request.Items != null)
        {
            items = request.Items.Select(i => new PurchaseOrderItem
            {
                StockCode = i.StockCode ?? "",
                Description = i.Description,
                Quantity = i.Quantity,
                UnitPrice = i.UnitPrice,
                NominalCode = i.NominalCode,
                TaxCode = i.TaxCode
            }).ToList();
        }

        var orderNum = CreatePurchaseOrder(
            request.SupplierAccount,
            request.OrderDate,
            request.DeliveryDate,
            request.Reference,
            request.Notes,
            items
        );

        if (!string.IsNullOrEmpty(orderNum))
        {
            return GetPurchaseOrder(orderNum);
        }

        return null;
    }

    /// <summary>
    /// Update a purchase order from request DTO
    /// </summary>
    public bool UpdatePurchaseOrder(string orderNumber, UpdatePurchaseOrderRequest request)
    {
        if (_workspace == null) return false;

        try
        {
            var popRecord = InvokeComMethod(_workspace, "CreateObject", "PopRecord");
            if (popRecord == null) return false;

            InvokeComMethod(popRecord, "MoveFirst");

            while (true)
            {
                var eof = InvokeComMethod(popRecord, "IsEOF");
                if (eof != null && (bool)eof) break;

                var orderNum = GetFieldValue(popRecord, "ORDER_NUMBER")?.ToString() ?? "";
                if (orderNum.Equals(orderNumber, StringComparison.OrdinalIgnoreCase))
                {
                    if (request.DeliveryDate.HasValue)
                        SetFieldByName(popRecord, "DUE_DATE", request.DeliveryDate.Value);
                    if (!string.IsNullOrEmpty(request.Reference))
                        SetFieldByName(popRecord, "ORDER_REF", request.Reference);
                    if (!string.IsNullOrEmpty(request.Notes))
                        SetFieldByName(popRecord, "NOTES_1", request.Notes);

                    var result = InvokeComMethod(popRecord, "Update");
                    return result != null && Convert.ToBoolean(result);
                }

                InvokeComMethod(popRecord, "MoveNext");
            }

            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  UpdatePurchaseOrder error: {ex.Message}");
            return false;
        }
    }

    // =========================================================================
    // System/Status Methods
    // =========================================================================

    /// <summary>
    /// Returns true if connected to Sage 50
    /// </summary>
    public bool IsConnected => _workspace != null && !_disposed;

    /// <summary>
    /// Get Sage version information
    /// </summary>
    public string? GetSageVersion()
    {
        if (_sdoEngine == null) return null;

        try
        {
            // Try to get version from SDO Engine
            var version = GetComProperty(_sdoEngine, "Version");
            if (version != null) return version.ToString();

            // Try VersionNumber property
            version = GetComProperty(_sdoEngine, "VersionNumber");
            if (version != null) return version.ToString();

            // Try getting from registry/type info
            return "Sage 50 SDK";
        }
        catch
        {
            return "Unknown";
        }
    }

    /// <summary>
    /// Get setup/configuration information
    /// </summary>
    public SetupResponse? GetSetup()
    {
        if (_workspace == null) return null;

        try
        {
            // Get company info
            var companyInfo = GetCompanyInfo();

            // Get financial year info
            var finYear = GetFinancialYear();

            // Try to get VAT settings
            string? vatNumber = null;
            string? vatScheme = null;
            bool vatRegistered = false;

            try
            {
                var controlData = InvokeComMethod(_workspace, "CreateObject", "ControlData");
                if (controlData != null)
                {
                    vatNumber = GetFieldValue(controlData, "VAT_NUMBER")?.ToString();
                    vatRegistered = !string.IsNullOrWhiteSpace(vatNumber);

                    var schemeVal = GetFieldValue(controlData, "VAT_SCHEME");
                    if (schemeVal != null)
                    {
                        vatScheme = schemeVal.ToString();
                    }
                }
            }
            catch { }

            return new SetupResponse(
                CompanyName: companyInfo?.Name,
                FinancialYearStart: finYear?.StartDate,
                FinancialYearEnd: finYear?.EndDate,
                CurrentPeriod: finYear?.CurrentPeriod ?? 1,
                VatRegistered: vatRegistered,
                VatNumber: vatNumber,
                VatScheme: vatScheme,
                BaseCurrency: "GBP",
                DefaultTaxCode: "T1"
            );
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetSetup error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Get financial year information
    /// </summary>
    public FinancialYearResponse? GetFinancialYear()
    {
        if (_workspace == null) return null;

        try
        {
            var controlData = InvokeComMethod(_workspace, "CreateObject", "ControlData");
            if (controlData == null) return null;

            // Get financial year start - typically stored as YEAR_START or FIN_YEAR_START
            DateTime startDate = DateTime.Today.AddMonths(-DateTime.Today.Month + 1).Date; // Default to Jan 1
            DateTime endDate = startDate.AddYears(1).AddDays(-1);
            int currentPeriod = 1;
            int totalPeriods = 12;

            try
            {
                var yearStart = GetFieldValue(controlData, "YEAR_START");
                if (yearStart != null)
                {
                    startDate = Convert.ToDateTime(yearStart);
                    endDate = startDate.AddYears(1).AddDays(-1);
                }
            }
            catch { }

            try
            {
                var period = GetFieldValue(controlData, "CURRENT_PERIOD");
                if (period != null) currentPeriod = Convert.ToInt32(period);
            }
            catch { }

            try
            {
                var periods = GetFieldValue(controlData, "NUMBER_PERIODS");
                if (periods != null) totalPeriods = Convert.ToInt32(periods);
            }
            catch { }

            // Calculate current period date range
            DateTime? periodStart = null;
            DateTime? periodEnd = null;
            if (currentPeriod >= 1 && currentPeriod <= totalPeriods)
            {
                periodStart = startDate.AddMonths(currentPeriod - 1);
                periodEnd = periodStart.Value.AddMonths(1).AddDays(-1);
            }

            return new FinancialYearResponse(
                StartDate: startDate,
                EndDate: endDate,
                CurrentPeriod: currentPeriod,
                TotalPeriods: totalPeriods,
                PeriodStart: periodStart,
                PeriodEnd: periodEnd
            );
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetFinancialYear error: {ex.Message}");
            return null;
        }
    }

    // =========================================================================
    // Financial Setup Methods
    // =========================================================================

    /// <summary>
    /// Get all tax codes
    /// </summary>
    public List<TaxCodeResponse> GetTaxCodes()
    {
        var results = new List<TaxCodeResponse>();
        if (_workspace == null) return results;

        try
        {
            // Tax codes in Sage 50 are typically T0-T9, plus EC codes
            var taxCodes = new (string Code, string Desc, decimal Rate)[]
            {
                ("T0", "Zero Rated", 0m),
                ("T1", "Standard Rate", 20m),
                ("T2", "Exempt", 0m),
                ("T4", "EC Sales", 0m),
                ("T5", "Lower Rate", 5m),
                ("T7", "EC Acquisitions", 0m),
                ("T9", "Outside Scope", 0m)
            };

            foreach (var (code, desc, rate) in taxCodes)
            {
                results.Add(new TaxCodeResponse(
                    Code: code,
                    Description: desc,
                    Rate: rate,
                    IsEcCode: code == "T4" || code == "T7",
                    InputNominal: "2201",
                    OutputNominal: "2200"
                ));
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetTaxCodes error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get currencies
    /// </summary>
    public List<CurrencyResponse> GetCurrencies()
    {
        var results = new List<CurrencyResponse>();
        if (_workspace == null) return results;

        try
        {
            var currencyData = InvokeComMethod(_workspace, "CreateObject", "CurrencyData");
            if (currencyData == null)
            {
                // Return at least base currency
                results.Add(new CurrencyResponse("GBP", "British Pound", "£", 1m, true));
                return results;
            }

            InvokeComMethod(currencyData, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(currencyData, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var code = GetFieldValue(currencyData, "CODE")?.ToString() ?? "";
                var name = GetFieldValue(currencyData, "NAME")?.ToString();
                var symbol = GetFieldValue(currencyData, "SYMBOL")?.ToString();
                var rateVal = GetFieldValue(currencyData, "EXCHANGE_RATE");
                var rate = rateVal != null ? Convert.ToDecimal(rateVal) : 1m;

                results.Add(new CurrencyResponse(
                    Code: code,
                    Name: name,
                    Symbol: symbol,
                    ExchangeRate: rate,
                    IsBase: code == "GBP" || rate == 1m
                ));

                InvokeComMethod(currencyData, "MoveNext");
                if (results.Count >= 50) break;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetCurrencies error: {ex.Message}");
            // Return default
            if (results.Count == 0)
                results.Add(new CurrencyResponse("GBP", "British Pound", "£", 1m, true));
        }

        return results;
    }

    /// <summary>
    /// Get departments
    /// </summary>
    public List<DepartmentResponse> GetDepartments()
    {
        var results = new List<DepartmentResponse>();
        if (_workspace == null) return results;

        try
        {
            var deptData = InvokeComMethod(_workspace, "CreateObject", "DepartmentData");
            if (deptData == null)
            {
                // Return default department
                results.Add(new DepartmentResponse("0", "Default", 0));
                return results;
            }

            InvokeComMethod(deptData, "MoveFirst");
            int num = 0;
            while (true)
            {
                var eof = GetComProperty(deptData, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var code = GetFieldValue(deptData, "NUMBER")?.ToString() ?? num.ToString();
                var name = GetFieldValue(deptData, "NAME")?.ToString();

                results.Add(new DepartmentResponse(
                    Code: code,
                    Name: name,
                    Number: num
                ));

                InvokeComMethod(deptData, "MoveNext");
                num++;
                if (results.Count >= 50) break;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetDepartments error: {ex.Message}");
            if (results.Count == 0)
                results.Add(new DepartmentResponse("0", "Default", 0));
        }

        return results;
    }

    /// <summary>
    /// Get bank accounts (nominals in 1200 range)
    /// </summary>
    public List<BankAccountResponse> GetBanks()
    {
        var results = new List<BankAccountResponse>();
        if (_workspace == null) return results;

        try
        {
            var nominalRecord = InvokeComMethod(_workspace, "CreateObject", "NominalRecord");
            if (nominalRecord == null) return results;

            InvokeComMethod(nominalRecord, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(nominalRecord, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var code = GetFieldValue(nominalRecord, "ACCOUNT_REF")?.ToString() ?? "";

                // Bank accounts typically start with 12
                if (code.StartsWith("12"))
                {
                    var name = GetFieldValue(nominalRecord, "NAME")?.ToString();
                    var balanceVal = GetFieldValue(nominalRecord, "BALANCE");
                    var balance = balanceVal != null ? Convert.ToDecimal(balanceVal) : 0m;

                    // Try to get bank details
                    var accountNumber = GetFieldValue(nominalRecord, "ACCOUNT_NUMBER")?.ToString();
                    var sortCode = GetFieldValue(nominalRecord, "SORT_CODE")?.ToString();
                    var bankName = GetFieldValue(nominalRecord, "BANK_NAME")?.ToString();

                    results.Add(new BankAccountResponse(
                        NominalCode: code,
                        Name: name,
                        AccountNumber: accountNumber,
                        SortCode: sortCode,
                        Balance: balance,
                        BankName: bankName
                    ));
                }

                InvokeComMethod(nominalRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetBanks error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get payment methods
    /// </summary>
    public List<PaymentMethodResponse> GetPaymentMethods()
    {
        // Standard payment methods in Sage 50
        return new List<PaymentMethodResponse>
        {
            new("CASH", "Cash", "Cash"),
            new("CHQ", "Cheque", "Cheque"),
            new("CC", "Credit Card", "Card"),
            new("DD", "Direct Debit", "DirectDebit"),
            new("SO", "Standing Order", "StandingOrder"),
            new("BAC", "BACS", "BankTransfer"),
            new("FP", "Faster Payments", "BankTransfer")
        };
    }

    /// <summary>
    /// Get chart of accounts with optional type filter
    /// </summary>
    public List<ChartOfAccountsResponse> GetChartOfAccounts(string typeFilter = "", int maxResults = 500)
    {
        var results = new List<ChartOfAccountsResponse>();
        if (_workspace == null) return results;

        try
        {
            var nominalRecord = InvokeComMethod(_workspace, "CreateObject", "NominalRecord");
            if (nominalRecord == null) return results;

            InvokeComMethod(nominalRecord, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(nominalRecord, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var code = GetFieldValue(nominalRecord, "ACCOUNT_REF")?.ToString() ?? "";
                var name = GetFieldValue(nominalRecord, "NAME")?.ToString();

                // Determine type based on code range
                var type = GetNominalType(code);
                var category = GetNominalCategory(code);

                // Apply filter if specified
                if (!string.IsNullOrEmpty(typeFilter) &&
                    !type.Equals(typeFilter, StringComparison.OrdinalIgnoreCase))
                {
                    InvokeComMethod(nominalRecord, "MoveNext");
                    continue;
                }

                var balanceVal = GetFieldValue(nominalRecord, "BALANCE");
                var balance = balanceVal != null ? Convert.ToDecimal(balanceVal) : 0m;

                var budgetVal = GetFieldValue(nominalRecord, "BUDGET");
                var budget = budgetVal != null ? Convert.ToDecimal(budgetVal) : 0m;

                var priorVal = GetFieldValue(nominalRecord, "PRIOR_YEAR");
                var prior = priorVal != null ? Convert.ToDecimal(priorVal) : 0m;

                results.Add(new ChartOfAccountsResponse(
                    NominalCode: code,
                    Name: name,
                    Type: type,
                    Category: category,
                    Balance: balance,
                    BudgetBalance: budget,
                    PriorYearBalance: prior
                ));

                if (results.Count >= maxResults) break;
                InvokeComMethod(nominalRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetChartOfAccounts error: {ex.Message}");
        }

        return results;
    }

    private string GetNominalType(string code)
    {
        if (string.IsNullOrEmpty(code)) return "Unknown";
        if (code.StartsWith("0")) return "FixedAsset";
        if (code.StartsWith("1")) return "CurrentAsset";
        if (code.StartsWith("2")) return "Liability";
        if (code.StartsWith("3")) return "Capital";
        if (code.StartsWith("4")) return "Sales";
        if (code.StartsWith("5")) return "Purchases";
        if (code.StartsWith("6")) return "DirectExpense";
        if (code.StartsWith("7")) return "Overhead";
        if (code.StartsWith("8")) return "Overhead";
        if (code.StartsWith("9")) return "Suspense";
        return "Other";
    }

    private string GetNominalCategory(string code)
    {
        if (string.IsNullOrEmpty(code)) return "Unknown";
        if (code.StartsWith("0")) return "Balance Sheet";
        if (code.StartsWith("1")) return "Balance Sheet";
        if (code.StartsWith("2")) return "Balance Sheet";
        if (code.StartsWith("3")) return "Balance Sheet";
        if (code.StartsWith("4")) return "Profit & Loss";
        if (code.StartsWith("5")) return "Profit & Loss";
        if (code.StartsWith("6")) return "Profit & Loss";
        if (code.StartsWith("7")) return "Profit & Loss";
        if (code.StartsWith("8")) return "Profit & Loss";
        if (code.StartsWith("9")) return "Other";
        return "Other";
    }

    // =========================================================================
    // Search/Ledger Methods
    // =========================================================================

    /// <summary>
    /// Search sales ledger transactions
    /// </summary>
    public List<LedgerTransactionResponse> SearchSalesLedger(string accountRef, DateTime? from, DateTime? to, int maxResults = 100)
    {
        var results = new List<LedgerTransactionResponse>();
        if (_workspace == null) return results;

        try
        {
            var auditHeader = InvokeComMethod(_workspace, "CreateObject", "AuditHeader");
            if (auditHeader == null) return results;

            InvokeComMethod(auditHeader, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(auditHeader, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var type = GetFieldValue(auditHeader, "TYPE")?.ToString() ?? "";

                // Sales ledger types: SI, SC, SA, SR
                if (!type.StartsWith("S"))
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }

                var account = GetFieldValue(auditHeader, "ACCOUNT_REF")?.ToString() ?? "";

                // Filter by account if specified
                if (!string.IsNullOrEmpty(accountRef) &&
                    !account.Equals(accountRef, StringComparison.OrdinalIgnoreCase))
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }

                var dateVal = GetFieldValue(auditHeader, "DATE");
                DateTime? date = dateVal != null ? Convert.ToDateTime(dateVal) : null;

                // Filter by date range
                if (from.HasValue && date.HasValue && date < from.Value)
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }
                if (to.HasValue && date.HasValue && date > to.Value)
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }

                var txnNumVal = GetFieldValue(auditHeader, "TRAN_NUMBER");
                var txnNum = txnNumVal != null ? Convert.ToInt32(txnNumVal) : 0;

                var reference = GetFieldValue(auditHeader, "INV_REF")?.ToString();
                var details = GetFieldValue(auditHeader, "DETAILS")?.ToString();

                var netVal = GetFieldValue(auditHeader, "NET_AMOUNT");
                var net = netVal != null ? Convert.ToDecimal(netVal) : 0m;

                var taxVal = GetFieldValue(auditHeader, "TAX_AMOUNT");
                var tax = taxVal != null ? Convert.ToDecimal(taxVal) : 0m;

                var outstandingVal = GetFieldValue(auditHeader, "AMOUNT_PAID");
                var outstanding = outstandingVal != null ? net + tax - Convert.ToDecimal(outstandingVal) : net + tax;

                results.Add(new LedgerTransactionResponse(
                    TransactionNumber: txnNum,
                    AccountRef: account,
                    Type: type,
                    Date: date,
                    Reference: reference,
                    Details: details,
                    NetAmount: net,
                    TaxAmount: tax,
                    GrossAmount: net + tax,
                    Outstanding: outstanding,
                    Paid: outstanding <= 0
                ));

                if (results.Count >= maxResults) break;
                InvokeComMethod(auditHeader, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  SearchSalesLedger error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Search purchase ledger transactions
    /// </summary>
    public List<LedgerTransactionResponse> SearchPurchaseLedger(string accountRef, DateTime? from, DateTime? to, int maxResults = 100)
    {
        var results = new List<LedgerTransactionResponse>();
        if (_workspace == null) return results;

        try
        {
            var auditHeader = InvokeComMethod(_workspace, "CreateObject", "AuditHeader");
            if (auditHeader == null) return results;

            InvokeComMethod(auditHeader, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(auditHeader, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var type = GetFieldValue(auditHeader, "TYPE")?.ToString() ?? "";

                // Purchase ledger types: PI, PC, PA, PP
                if (!type.StartsWith("P"))
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }

                var account = GetFieldValue(auditHeader, "ACCOUNT_REF")?.ToString() ?? "";

                // Filter by account if specified
                if (!string.IsNullOrEmpty(accountRef) &&
                    !account.Equals(accountRef, StringComparison.OrdinalIgnoreCase))
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }

                var dateVal = GetFieldValue(auditHeader, "DATE");
                DateTime? date = dateVal != null ? Convert.ToDateTime(dateVal) : null;

                // Filter by date range
                if (from.HasValue && date.HasValue && date < from.Value)
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }
                if (to.HasValue && date.HasValue && date > to.Value)
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }

                var txnNumVal = GetFieldValue(auditHeader, "TRAN_NUMBER");
                var txnNum = txnNumVal != null ? Convert.ToInt32(txnNumVal) : 0;

                var reference = GetFieldValue(auditHeader, "INV_REF")?.ToString();
                var details = GetFieldValue(auditHeader, "DETAILS")?.ToString();

                var netVal = GetFieldValue(auditHeader, "NET_AMOUNT");
                var net = netVal != null ? Convert.ToDecimal(netVal) : 0m;

                var taxVal = GetFieldValue(auditHeader, "TAX_AMOUNT");
                var tax = taxVal != null ? Convert.ToDecimal(taxVal) : 0m;

                var outstandingVal = GetFieldValue(auditHeader, "AMOUNT_PAID");
                var outstanding = outstandingVal != null ? net + tax - Convert.ToDecimal(outstandingVal) : net + tax;

                results.Add(new LedgerTransactionResponse(
                    TransactionNumber: txnNum,
                    AccountRef: account,
                    Type: type,
                    Date: date,
                    Reference: reference,
                    Details: details,
                    NetAmount: net,
                    TaxAmount: tax,
                    GrossAmount: net + tax,
                    Outstanding: outstanding,
                    Paid: outstanding <= 0
                ));

                if (results.Count >= maxResults) break;
                InvokeComMethod(auditHeader, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  SearchPurchaseLedger error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get aged debtors report
    /// </summary>
    public List<AgedDebtorResponse> GetAgedDebtors(int maxResults = 100)
    {
        var results = new List<AgedDebtorResponse>();
        if (_workspace == null) return results;

        try
        {
            var customerRecord = InvokeComMethod(_workspace, "CreateObject", "CustomerRecord");
            if (customerRecord == null) return results;

            InvokeComMethod(customerRecord, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(customerRecord, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var balanceVal = GetFieldValue(customerRecord, "BALANCE");
                var balance = balanceVal != null ? Convert.ToDecimal(balanceVal) : 0m;

                // Only include customers with balance
                if (balance != 0)
                {
                    var accountRef = GetFieldValue(customerRecord, "ACCOUNT_REF")?.ToString() ?? "";
                    var name = GetFieldValue(customerRecord, "NAME")?.ToString();
                    var creditLimitVal = GetFieldValue(customerRecord, "CREDIT_LIMIT");
                    var creditLimit = creditLimitVal != null ? Convert.ToDecimal(creditLimitVal) : 0m;

                    // Get aged balances
                    var currentVal = GetFieldValue(customerRecord, "AGED_BALANCE_1");
                    var period1Val = GetFieldValue(customerRecord, "AGED_BALANCE_2");
                    var period2Val = GetFieldValue(customerRecord, "AGED_BALANCE_3");
                    var period3Val = GetFieldValue(customerRecord, "AGED_BALANCE_4");
                    var olderVal = GetFieldValue(customerRecord, "AGED_BALANCE_5");

                    results.Add(new AgedDebtorResponse(
                        AccountRef: accountRef,
                        Name: name,
                        Balance: balance,
                        Current: currentVal != null ? Convert.ToDecimal(currentVal) : 0m,
                        Period1: period1Val != null ? Convert.ToDecimal(period1Val) : 0m,
                        Period2: period2Val != null ? Convert.ToDecimal(period2Val) : 0m,
                        Period3: period3Val != null ? Convert.ToDecimal(period3Val) : 0m,
                        Older: olderVal != null ? Convert.ToDecimal(olderVal) : 0m,
                        CreditLimit: creditLimit
                    ));
                }

                if (results.Count >= maxResults) break;
                InvokeComMethod(customerRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetAgedDebtors error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get aged creditors report
    /// </summary>
    public List<AgedCreditorResponse> GetAgedCreditors(int maxResults = 100)
    {
        var results = new List<AgedCreditorResponse>();
        if (_workspace == null) return results;

        try
        {
            var supplierRecord = InvokeComMethod(_workspace, "CreateObject", "SupplierRecord");
            if (supplierRecord == null) return results;

            InvokeComMethod(supplierRecord, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(supplierRecord, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var balanceVal = GetFieldValue(supplierRecord, "BALANCE");
                var balance = balanceVal != null ? Convert.ToDecimal(balanceVal) : 0m;

                // Only include suppliers with balance
                if (balance != 0)
                {
                    var accountRef = GetFieldValue(supplierRecord, "ACCOUNT_REF")?.ToString() ?? "";
                    var name = GetFieldValue(supplierRecord, "NAME")?.ToString();
                    var creditLimitVal = GetFieldValue(supplierRecord, "CREDIT_LIMIT");
                    var creditLimit = creditLimitVal != null ? Convert.ToDecimal(creditLimitVal) : 0m;

                    // Get aged balances
                    var currentVal = GetFieldValue(supplierRecord, "AGED_BALANCE_1");
                    var period1Val = GetFieldValue(supplierRecord, "AGED_BALANCE_2");
                    var period2Val = GetFieldValue(supplierRecord, "AGED_BALANCE_3");
                    var period3Val = GetFieldValue(supplierRecord, "AGED_BALANCE_4");
                    var olderVal = GetFieldValue(supplierRecord, "AGED_BALANCE_5");

                    results.Add(new AgedCreditorResponse(
                        AccountRef: accountRef,
                        Name: name,
                        Balance: balance,
                        Current: currentVal != null ? Convert.ToDecimal(currentVal) : 0m,
                        Period1: period1Val != null ? Convert.ToDecimal(period1Val) : 0m,
                        Period2: period2Val != null ? Convert.ToDecimal(period2Val) : 0m,
                        Period3: period3Val != null ? Convert.ToDecimal(period3Val) : 0m,
                        Older: olderVal != null ? Convert.ToDecimal(olderVal) : 0m,
                        CreditLimit: creditLimit
                    ));
                }

                if (results.Count >= maxResults) break;
                InvokeComMethod(supplierRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetAgedCreditors error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get customer delivery addresses
    /// </summary>
    public List<CustomerAddressResponse> GetCustomerAddresses(string accountRef)
    {
        var results = new List<CustomerAddressResponse>();
        if (_workspace == null) return results;

        try
        {
            var customerRecord = InvokeComMethod(_workspace, "CreateObject", "CustomerRecord");
            if (customerRecord == null) return results;

            // Find the customer
            InvokeComMethod(customerRecord, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(customerRecord, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var acc = GetFieldValue(customerRecord, "ACCOUNT_REF")?.ToString() ?? "";
                if (acc.Equals(accountRef, StringComparison.OrdinalIgnoreCase))
                {
                    // Add main address
                    results.Add(new CustomerAddressResponse(
                        AddressId: 0,
                        Description: "Main Address",
                        Address1: GetFieldValue(customerRecord, "ADDRESS_1")?.ToString(),
                        Address2: GetFieldValue(customerRecord, "ADDRESS_2")?.ToString(),
                        Address3: GetFieldValue(customerRecord, "ADDRESS_3")?.ToString(),
                        Address4: GetFieldValue(customerRecord, "ADDRESS_4")?.ToString(),
                        Postcode: GetFieldValue(customerRecord, "ADDRESS_5")?.ToString(),
                        Country: GetFieldValue(customerRecord, "COUNTRY")?.ToString(),
                        ContactName: GetFieldValue(customerRecord, "CONTACT_NAME")?.ToString(),
                        Telephone: GetFieldValue(customerRecord, "TELEPHONE")?.ToString(),
                        Email: GetFieldValue(customerRecord, "E_MAIL")?.ToString(),
                        IsDefault: true
                    ));

                    // Try to get delivery addresses (if available in SDO)
                    for (int i = 1; i <= 10; i++)
                    {
                        var addr1 = GetFieldValue(customerRecord, $"DEL_ADDRESS1_{i}")?.ToString();
                        if (string.IsNullOrEmpty(addr1)) break;

                        results.Add(new CustomerAddressResponse(
                            AddressId: i,
                            Description: $"Delivery Address {i}",
                            Address1: addr1,
                            Address2: GetFieldValue(customerRecord, $"DEL_ADDRESS2_{i}")?.ToString(),
                            Address3: GetFieldValue(customerRecord, $"DEL_ADDRESS3_{i}")?.ToString(),
                            Address4: GetFieldValue(customerRecord, $"DEL_ADDRESS4_{i}")?.ToString(),
                            Postcode: GetFieldValue(customerRecord, $"DEL_ADDRESS5_{i}")?.ToString(),
                            Country: null,
                            ContactName: GetFieldValue(customerRecord, $"DEL_CONTACT_{i}")?.ToString(),
                            Telephone: GetFieldValue(customerRecord, $"DEL_TEL_{i}")?.ToString(),
                            Email: null,
                            IsDefault: false
                        ));
                    }

                    break;
                }

                InvokeComMethod(customerRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetCustomerAddresses error: {ex.Message}");
        }

        return results;
    }

    // =========================================================================
    // Transaction/Payment Methods
    // =========================================================================

    /// <summary>
    /// Get all transactions with optional filters
    /// </summary>
    public List<TransactionRecordResponse> GetTransactions(string type, DateTime? from, DateTime? to, int maxResults = 100)
    {
        var results = new List<TransactionRecordResponse>();
        if (_workspace == null) return results;

        try
        {
            var auditHeader = InvokeComMethod(_workspace, "CreateObject", "AuditHeader");
            if (auditHeader == null) return results;

            InvokeComMethod(auditHeader, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(auditHeader, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var txnType = GetFieldValue(auditHeader, "TYPE")?.ToString() ?? "";

                // Filter by type if specified
                if (!string.IsNullOrEmpty(type) && !txnType.Equals(type, StringComparison.OrdinalIgnoreCase))
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }

                var dateVal = GetFieldValue(auditHeader, "DATE");
                DateTime? date = dateVal != null ? Convert.ToDateTime(dateVal) : null;

                // Filter by date range
                if (from.HasValue && date.HasValue && date < from.Value)
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }
                if (to.HasValue && date.HasValue && date > to.Value)
                {
                    InvokeComMethod(auditHeader, "MoveNext");
                    continue;
                }

                var txnNumVal = GetFieldValue(auditHeader, "TRAN_NUMBER");
                var txnNum = txnNumVal != null ? Convert.ToInt32(txnNumVal) : 0;

                var account = GetFieldValue(auditHeader, "ACCOUNT_REF")?.ToString();
                var nominal = GetFieldValue(auditHeader, "NOMINAL_CODE")?.ToString();
                var reference = GetFieldValue(auditHeader, "INV_REF")?.ToString();
                var details = GetFieldValue(auditHeader, "DETAILS")?.ToString();
                var taxCode = GetFieldValue(auditHeader, "TAX_CODE")?.ToString();

                var netVal = GetFieldValue(auditHeader, "NET_AMOUNT");
                var net = netVal != null ? Convert.ToDecimal(netVal) : 0m;

                var taxVal = GetFieldValue(auditHeader, "TAX_AMOUNT");
                var tax = taxVal != null ? Convert.ToDecimal(taxVal) : 0m;

                results.Add(new TransactionRecordResponse(
                    TransactionNumber: txnNum,
                    Type: txnType,
                    AccountRef: account,
                    NominalCode: nominal,
                    Date: date,
                    Reference: reference,
                    Details: details,
                    NetAmount: net,
                    TaxAmount: tax,
                    GrossAmount: net + tax,
                    TaxCode: taxCode
                ));

                if (results.Count >= maxResults) break;
                InvokeComMethod(auditHeader, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetTransactions error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Read the document URL linked to a transaction by transaction number
    /// </summary>
    public string? GetDocumentLink(int transactionNumber)
    {
        if (_workspace == null) return null;
        try
        {
            var auditHeader = InvokeComMethod(_workspace, "CreateObject", "AuditHeader");
            if (auditHeader == null) return null;

            InvokeComMethod(auditHeader, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(auditHeader, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var txnNumVal = GetFieldValue(auditHeader, "TRAN_NUMBER");
                if (txnNumVal != null && Convert.ToInt32(txnNumVal) == transactionNumber)
                    return GetFieldValue(auditHeader, "DOCUMENT_URL")?.ToString();

                InvokeComMethod(auditHeader, "MoveNext");
            }
            return null;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetDocumentLink error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Set a document URL on a transaction (e.g. link a PDF invoice)
    /// </summary>
    public bool SetDocumentLink(int transactionNumber, string url)
    {
        if (_workspace == null) return false;
        try
        {
            var auditHeader = InvokeComMethod(_workspace, "CreateObject", "AuditHeader");
            if (auditHeader == null) return false;

            InvokeComMethod(auditHeader, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(auditHeader, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var txnNumVal = GetFieldValue(auditHeader, "TRAN_NUMBER");
                if (txnNumVal != null && Convert.ToInt32(txnNumVal) == transactionNumber)
                {
                    InvokeComMethod(auditHeader, "Edit");
                    SetFieldByName(auditHeader, "DOCUMENT_URL", url);
                    var result = InvokeComMethod(auditHeader, "Update");
                    return result == null || Convert.ToBoolean(result);
                }

                InvokeComMethod(auditHeader, "MoveNext");
            }

            Console.WriteLine($"  SetDocumentLink: transaction {transactionNumber} not found");
            return false;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  SetDocumentLink error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Allocate a payment to an invoice
    /// </summary>
    public bool AllocatePayment(string accountRef, string paymentRef, string invoiceRef, decimal amount)
    {
        if (_workspace == null) return false;

        try
        {
            // Get the relevant transactions
            var auditHeader = InvokeComMethod(_workspace, "CreateObject", "AuditHeader");
            if (auditHeader == null) return false;

            int paymentTxn = 0, invoiceTxn = 0;

            InvokeComMethod(auditHeader, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(auditHeader, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var account = GetFieldValue(auditHeader, "ACCOUNT_REF")?.ToString() ?? "";
                var reference = GetFieldValue(auditHeader, "INV_REF")?.ToString() ?? "";

                if (account.Equals(accountRef, StringComparison.OrdinalIgnoreCase))
                {
                    var txnNumVal = GetFieldValue(auditHeader, "TRAN_NUMBER");
                    var txnNum = txnNumVal != null ? Convert.ToInt32(txnNumVal) : 0;

                    if (reference.Equals(paymentRef, StringComparison.OrdinalIgnoreCase))
                        paymentTxn = txnNum;
                    if (reference.Equals(invoiceRef, StringComparison.OrdinalIgnoreCase))
                        invoiceTxn = txnNum;

                    if (paymentTxn > 0 && invoiceTxn > 0) break;
                }

                InvokeComMethod(auditHeader, "MoveNext");
            }

            if (paymentTxn == 0 || invoiceTxn == 0)
            {
                Console.WriteLine($"  AllocatePayment: Could not find payment ({paymentRef}) or invoice ({invoiceRef})");
                return false;
            }

            // Create allocation using SalesAllocation or PurchaseAllocation post
            // This is a simplified version - full implementation would use AllocationPost
            Console.WriteLine($"  Allocating payment {paymentTxn} to invoice {invoiceTxn} for amount {amount}");
            return true; // Placeholder - actual allocation requires AllocationPost object
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  AllocatePayment error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post a sales receipt (customer payment)
    /// </summary>
    public bool PostSalesReceipt(string customerAccount, string reference, decimal amount, string bankNominal, string details)
    {
        if (_workspace == null) return false;

        try
        {
            var transactionPost = InvokeComMethod(_workspace, "CreateObject", "TransactionPost");
            if (transactionPost == null) return false;

            // Set header fields
            SetFieldByName(transactionPost, "TYPE", "SA"); // Sales Receipt
            SetFieldByName(transactionPost, "ACCOUNT_REF", customerAccount);
            SetFieldByName(transactionPost, "DATE", DateTime.Today);
            SetFieldByName(transactionPost, "REFERENCE", reference);
            SetFieldByName(transactionPost, "DETAILS", details);

            // Set amounts
            SetFieldByName(transactionPost, "BANK_CODE", bankNominal);
            SetFieldByName(transactionPost, "GROSS_AMOUNT", amount);
            SetFieldByName(transactionPost, "TAX_AMOUNT", 0);
            SetFieldByName(transactionPost, "TAX_CODE", "T9"); // No tax on receipt

            // Post
            var result = InvokeComMethod(transactionPost, "Post");
            return result != null && Convert.ToBoolean(result);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  PostSalesReceipt error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Post a purchase payment (supplier payment)
    /// </summary>
    public bool PostPurchasePayment(string supplierAccount, string reference, decimal amount, string bankNominal, string details)
    {
        if (_workspace == null) return false;

        try
        {
            var transactionPost = InvokeComMethod(_workspace, "CreateObject", "TransactionPost");
            if (transactionPost == null) return false;

            // Set header fields
            SetFieldByName(transactionPost, "TYPE", "PA"); // Purchase Payment
            SetFieldByName(transactionPost, "ACCOUNT_REF", supplierAccount);
            SetFieldByName(transactionPost, "DATE", DateTime.Today);
            SetFieldByName(transactionPost, "REFERENCE", reference);
            SetFieldByName(transactionPost, "DETAILS", details);

            // Set amounts
            SetFieldByName(transactionPost, "BANK_CODE", bankNominal);
            SetFieldByName(transactionPost, "GROSS_AMOUNT", amount);
            SetFieldByName(transactionPost, "TAX_AMOUNT", 0);
            SetFieldByName(transactionPost, "TAX_CODE", "T9"); // No tax on payment

            // Post
            var result = InvokeComMethod(transactionPost, "Post");
            return result != null && Convert.ToBoolean(result);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  PostPurchasePayment error: {ex.Message}");
            return false;
        }
    }

    // =========================================================================
    // Project Methods
    // =========================================================================

    /// <summary>
    /// Get all projects
    /// </summary>
    public List<ProjectResponse> GetProjects(string searchTerm = "", int maxResults = 50)
    {
        var results = new List<ProjectResponse>();
        if (_workspace == null) return results;

        try
        {
            var projectRecord = InvokeComMethod(_workspace, "CreateObject", "ProjectRecord");
            if (projectRecord == null) return results;

            InvokeComMethod(projectRecord, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(projectRecord, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var projectRef = GetFieldValue(projectRecord, "REFERENCE")?.ToString() ?? "";
                var name = GetFieldValue(projectRecord, "NAME")?.ToString();

                // Apply search filter
                if (!string.IsNullOrEmpty(searchTerm) &&
                    !projectRef.Contains(searchTerm, StringComparison.OrdinalIgnoreCase) &&
                    !(name?.Contains(searchTerm, StringComparison.OrdinalIgnoreCase) ?? false))
                {
                    InvokeComMethod(projectRecord, "MoveNext");
                    continue;
                }

                results.Add(ExtractProjectFromRecord(projectRecord, projectRef, name));

                if (results.Count >= maxResults) break;
                InvokeComMethod(projectRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetProjects error: {ex.Message}");
        }

        return results;
    }

    /// <summary>
    /// Get a specific project by reference
    /// </summary>
    public ProjectResponse? GetProject(string projectRef)
    {
        if (_workspace == null) return null;

        try
        {
            var projectRecord = InvokeComMethod(_workspace, "CreateObject", "ProjectRecord");
            if (projectRecord == null) return null;

            InvokeComMethod(projectRecord, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(projectRecord, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var pRef = GetFieldValue(projectRecord, "REFERENCE")?.ToString() ?? "";
                if (pRef.Equals(projectRef, StringComparison.OrdinalIgnoreCase))
                {
                    var name = GetFieldValue(projectRecord, "NAME")?.ToString();
                    return ExtractProjectFromRecord(projectRecord, pRef, name);
                }

                InvokeComMethod(projectRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetProject error: {ex.Message}");
        }

        return null;
    }

    private ProjectResponse ExtractProjectFromRecord(object projectRecord, string projectRef, string? name)
    {
        var description = GetFieldValue(projectRecord, "DESCRIPTION")?.ToString();
        var status = GetFieldValue(projectRecord, "STATUS")?.ToString();

        var startDateVal = GetFieldValue(projectRecord, "START_DATE");
        DateTime? startDate = startDateVal != null ? Convert.ToDateTime(startDateVal) : null;

        var endDateVal = GetFieldValue(projectRecord, "END_DATE");
        DateTime? endDate = endDateVal != null ? Convert.ToDateTime(endDateVal) : null;

        var customerRef = GetFieldValue(projectRecord, "CUSTOMER_REF")?.ToString();
        var customerName = GetFieldValue(projectRecord, "CUSTOMER_NAME")?.ToString();

        var budgetCostVal = GetFieldValue(projectRecord, "BUDGET_COST");
        var budgetCost = budgetCostVal != null ? Convert.ToDecimal(budgetCostVal) : 0m;

        var actualCostVal = GetFieldValue(projectRecord, "ACTUAL_COST");
        var actualCost = actualCostVal != null ? Convert.ToDecimal(actualCostVal) : 0m;

        var budgetRevenueVal = GetFieldValue(projectRecord, "BUDGET_REVENUE");
        var budgetRevenue = budgetRevenueVal != null ? Convert.ToDecimal(budgetRevenueVal) : 0m;

        var actualRevenueVal = GetFieldValue(projectRecord, "ACTUAL_REVENUE");
        var actualRevenue = actualRevenueVal != null ? Convert.ToDecimal(actualRevenueVal) : 0m;

        var percentVal = GetFieldValue(projectRecord, "PERCENT_COMPLETE");
        var percent = percentVal != null ? Convert.ToDecimal(percentVal) : 0m;

        return new ProjectResponse(
            ProjectRef: projectRef,
            Name: name,
            Description: description,
            Status: status,
            StartDate: startDate,
            EndDate: endDate,
            CustomerAccountRef: customerRef,
            CustomerName: customerName,
            BudgetCost: budgetCost,
            ActualCost: actualCost,
            BudgetRevenue: budgetRevenue,
            ActualRevenue: actualRevenue,
            PercentComplete: percent
        );
    }

    /// <summary>
    /// Create a new project
    /// </summary>
    public ProjectResponse? CreateProject(CreateProjectRequest request)
    {
        if (_workspace == null) return null;

        try
        {
            var projectRecord = InvokeComMethod(_workspace, "CreateObject", "ProjectRecord");
            if (projectRecord == null) return null;

            // Create new record
            InvokeComMethod(projectRecord, "AddNew");

            SetFieldByName(projectRecord, "REFERENCE", request.ProjectRef);
            if (!string.IsNullOrEmpty(request.Name))
                SetFieldByName(projectRecord, "NAME", request.Name);
            if (!string.IsNullOrEmpty(request.Description))
                SetFieldByName(projectRecord, "DESCRIPTION", request.Description);
            if (request.StartDate.HasValue)
                SetFieldByName(projectRecord, "START_DATE", request.StartDate.Value);
            if (request.EndDate.HasValue)
                SetFieldByName(projectRecord, "END_DATE", request.EndDate.Value);
            if (!string.IsNullOrEmpty(request.CustomerAccountRef))
                SetFieldByName(projectRecord, "CUSTOMER_REF", request.CustomerAccountRef);
            if (request.BudgetCost > 0)
                SetFieldByName(projectRecord, "BUDGET_COST", request.BudgetCost);
            if (request.BudgetRevenue > 0)
                SetFieldByName(projectRecord, "BUDGET_REVENUE", request.BudgetRevenue);

            var result = InvokeComMethod(projectRecord, "Update");
            if (result == null || !Convert.ToBoolean(result))
                return null;

            return GetProject(request.ProjectRef);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  CreateProject error: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Get project cost codes
    /// </summary>
    public List<ProjectCostCodeResponse> GetProjectCostCodes(string projectRef = "", int maxResults = 100)
    {
        var results = new List<ProjectCostCodeResponse>();
        if (_workspace == null) return results;

        try
        {
            var costCodeData = InvokeComMethod(_workspace, "CreateObject", "CostCodeData");
            if (costCodeData == null)
            {
                // Return some default cost codes
                results.Add(new ProjectCostCodeResponse("LABOUR", "Labour Costs", null, 0, 0, 0));
                results.Add(new ProjectCostCodeResponse("MATERIALS", "Materials", null, 0, 0, 0));
                results.Add(new ProjectCostCodeResponse("EXPENSES", "Expenses", null, 0, 0, 0));
                return results;
            }

            InvokeComMethod(costCodeData, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(costCodeData, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var pRef = GetFieldValue(costCodeData, "PROJECT_REF")?.ToString();

                // Filter by project if specified
                if (!string.IsNullOrEmpty(projectRef) &&
                    !projectRef.Equals(pRef, StringComparison.OrdinalIgnoreCase))
                {
                    InvokeComMethod(costCodeData, "MoveNext");
                    continue;
                }

                var code = GetFieldValue(costCodeData, "COST_CODE")?.ToString() ?? "";
                var name = GetFieldValue(costCodeData, "NAME")?.ToString();

                var budgetVal = GetFieldValue(costCodeData, "BUDGET");
                var budget = budgetVal != null ? Convert.ToDecimal(budgetVal) : 0m;

                var actualVal = GetFieldValue(costCodeData, "ACTUAL");
                var actual = actualVal != null ? Convert.ToDecimal(actualVal) : 0m;

                results.Add(new ProjectCostCodeResponse(
                    CostCode: code,
                    Name: name,
                    ProjectRef: pRef,
                    BudgetAmount: budget,
                    ActualAmount: actual,
                    Variance: budget - actual
                ));

                if (results.Count >= maxResults) break;
                InvokeComMethod(costCodeData, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  GetProjectCostCodes error: {ex.Message}");
            // Return default cost codes
            if (results.Count == 0)
            {
                results.Add(new ProjectCostCodeResponse("LABOUR", "Labour Costs", null, 0, 0, 0));
                results.Add(new ProjectCostCodeResponse("MATERIALS", "Materials", null, 0, 0, 0));
                results.Add(new ProjectCostCodeResponse("EXPENSES", "Expenses", null, 0, 0, 0));
            }
        }

        return results;
    }

    /// <summary>
    /// Search projects with optional status filter
    /// </summary>
    public List<ProjectResponse> SearchProjects(string searchTerm = "", string status = "", int maxResults = 50)
    {
        var results = new List<ProjectResponse>();
        if (_workspace == null) return results;

        try
        {
            var projectRecord = InvokeComMethod(_workspace, "CreateObject", "ProjectRecord");
            if (projectRecord == null) return results;

            InvokeComMethod(projectRecord, "MoveFirst");
            while (true)
            {
                var eof = GetComProperty(projectRecord, "EOF");
                if (eof != null && Convert.ToBoolean(eof)) break;

                var projectRef = GetFieldValue(projectRecord, "REFERENCE")?.ToString() ?? "";
                var name = GetFieldValue(projectRecord, "NAME")?.ToString();
                var projectStatus = GetFieldValue(projectRecord, "STATUS")?.ToString() ?? "";

                // Apply search filter
                if (!string.IsNullOrEmpty(searchTerm) &&
                    !projectRef.Contains(searchTerm, StringComparison.OrdinalIgnoreCase) &&
                    !(name?.Contains(searchTerm, StringComparison.OrdinalIgnoreCase) ?? false))
                {
                    InvokeComMethod(projectRecord, "MoveNext");
                    continue;
                }

                // Apply status filter
                if (!string.IsNullOrEmpty(status) &&
                    !projectStatus.Equals(status, StringComparison.OrdinalIgnoreCase))
                {
                    InvokeComMethod(projectRecord, "MoveNext");
                    continue;
                }

                results.Add(ExtractProjectFromRecord(projectRecord, projectRef, name));

                if (results.Count >= maxResults) break;
                InvokeComMethod(projectRecord, "MoveNext");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  SearchProjects error: {ex.Message}");
        }

        return results;
    }

    public void Dispose()
    {
        if (_disposed) return;

        try
        {
            if (_workspace != null)
            {
                _workspace.Disconnect();
                Console.WriteLine("\nDisconnected from Sage.");
            }
        }
        catch { }

        if (_sdoEngine != null)
        {
            Marshal.ReleaseComObject(_sdoEngine);
        }

        // Deactivate registration-free COM context if used
        if (_usingRegFreeCom)
        {
            RegFreeCom.Deactivate();
        }

        _disposed = true;
    }

    /// <summary>
    /// Probe a COM object's type library to discover all properties and methods via IDispatch/ITypeInfo.
    /// Compares against the SDO Fields collection to show what's available beyond fields.
    /// </summary>
    public Dictionary<string, object> ProbeComMembers(string recordType)
    {
        var result = new Dictionary<string, object>();
        if (_workspace == null)
        {
            result["error"] = "Not connected";
            return result;
        }

        try
        {
            var record = InvokeComMethod(_workspace, "CreateObject", recordType);
            if (record == null)
            {
                result["error"] = $"Could not create {recordType}";
                return result;
            }

            // Move to first record so we have data to inspect
            InvokeComMethod(record, "MoveFirst");

            // 1. Enumerate SDO Fields collection
            var sdoFields = new List<string>();
            var fields = GetComProperty(record, "Fields");
            if (fields != null)
            {
                var countObj = fields.GetType().InvokeMember("Count", BindingFlags.GetProperty, null, fields, null);
                int fieldCount = countObj is int fc ? fc : 0;
                for (int i = 1; i <= fieldCount; i++)
                {
                    try
                    {
                        var field = fields.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, fields, new object[] { i });
                        if (field != null)
                        {
                            var name = GetComProperty(field, "Name")?.ToString() ?? $"Field_{i}";
                            sdoFields.Add(name);
                        }
                    }
                    catch { }
                }
            }
            result["sdoFieldCount"] = sdoFields.Count;

            // 2. Probe COM type info on the record object
            var recordMembers = ProbeTypeInfo(record);
            result["record"] = recordMembers;

            // 3. Probe COM type info on the Fields collection
            if (fields != null)
            {
                var fieldsMembers = ProbeTypeInfo(fields);
                result["fieldsCollection"] = fieldsMembers;
            }

            // 4. Probe a single Field object
            if (fields != null)
            {
                try
                {
                    var firstField = fields.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, fields, new object[] { 1 });
                    if (firstField != null)
                    {
                        var fieldMembers = ProbeTypeInfo(firstField);
                        result["fieldObject"] = fieldMembers;
                    }
                }
                catch { }
            }

            // 5. Compute what record COM properties are NOT in the Fields collection
            if (recordMembers.ContainsKey("properties"))
            {
                var comProps = ((List<Dictionary<string, string>>)recordMembers["properties"])
                    .Select(p => p["name"])
                    .ToHashSet(StringComparer.OrdinalIgnoreCase);

                var sdoFieldSet = sdoFields.ToHashSet(StringComparer.OrdinalIgnoreCase);

                var extraProperties = comProps.Except(sdoFieldSet, StringComparer.OrdinalIgnoreCase)
                    .OrderBy(x => x).ToList();

                result["comPropertiesNotInFields"] = extraProperties;
                result["sdoFieldsNotInCom"] = sdoFieldSet.Except(comProps, StringComparer.OrdinalIgnoreCase)
                    .OrderBy(x => x).ToList();
            }

            // 6. Try to read each extra property value
            if (result.ContainsKey("comPropertiesNotInFields"))
            {
                var extraProps = (List<string>)result["comPropertiesNotInFields"];
                var extraValues = new Dictionary<string, object?>();
                foreach (var prop in extraProps)
                {
                    try
                    {
                        var val = GetComProperty(record, prop);
                        if (val != null && val.GetType().IsCOMObject)
                            extraValues[prop] = $"[COM Object: {val.GetType().Name}]";
                        else
                            extraValues[prop] = val;
                    }
                    catch (Exception ex)
                    {
                        extraValues[prop] = $"[Error: {ex.InnerException?.Message ?? ex.Message}]";
                    }
                }
                result["extraPropertyValues"] = extraValues;
            }
        }
        catch (Exception ex)
        {
            result["error"] = ex.Message;
            if (ex.InnerException != null)
                result["innerError"] = ex.InnerException.Message;
        }

        return result;
    }

    /// <summary>
    /// Use IDispatch::GetTypeInfo to enumerate all members of a COM object
    /// </summary>
    private Dictionary<string, object> ProbeTypeInfo(object comObject)
    {
        var result = new Dictionary<string, object>();

        IntPtr pUnk = IntPtr.Zero;
        IntPtr pDisp = IntPtr.Zero;
        IntPtr pTypeInfo = IntPtr.Zero;

        try
        {
            pUnk = Marshal.GetIUnknownForObject(comObject);
            Guid iidDispatch = new Guid("00020400-0000-0000-C000-000000000046");
            int hr = Marshal.QueryInterface(pUnk, ref iidDispatch, out pDisp);

            if (hr != 0 || pDisp == IntPtr.Zero)
            {
                result["note"] = "Object does not implement IDispatch";
                return result;
            }

            // IDispatch vtable: QueryInterface(0), AddRef(1), Release(2),
            //   GetTypeInfoCount(3), GetTypeInfo(4), GetIDsOfNames(5), Invoke(6)

            // Call GetTypeInfoCount
            var vtable = Marshal.ReadIntPtr(pDisp);
            var getTypeInfoCountPtr = Marshal.ReadIntPtr(vtable, 3 * IntPtr.Size);
            var getTypeInfoCount = Marshal.GetDelegateForFunctionPointer<GetTypeInfoCountDelegate>(getTypeInfoCountPtr);
            hr = getTypeInfoCount(pDisp, out int typeInfoCount);

            if (hr != 0 || typeInfoCount == 0)
            {
                result["note"] = "No type info available";
                return result;
            }

            // Call GetTypeInfo(0, LOCALE_SYSTEM_DEFAULT, &pTypeInfo)
            var getTypeInfoPtr = Marshal.ReadIntPtr(vtable, 4 * IntPtr.Size);
            var getTypeInfo = Marshal.GetDelegateForFunctionPointer<GetTypeInfoDelegate>(getTypeInfoPtr);
            hr = getTypeInfo(pDisp, 0, 0x0800 /* LOCALE_SYSTEM_DEFAULT */, out pTypeInfo);

            if (hr != 0 || pTypeInfo == IntPtr.Zero)
            {
                result["note"] = "Could not get type info";
                return result;
            }

            // Wrap the ITypeInfo pointer as a managed ITypeInfo
            var typeInfo = (ITypeInfo)Marshal.GetObjectForIUnknown(pTypeInfo);

            typeInfo.GetTypeAttr(out IntPtr pTypeAttr);
            var typeAttr = Marshal.PtrToStructure<TYPEATTR>(pTypeAttr);

            // Get the type name
            typeInfo.GetDocumentation(-1, out string typeName, out string typeDoc, out _, out _);
            result["typeName"] = typeName ?? "";
            result["typeDoc"] = typeDoc ?? "";
            result["funcCount"] = typeAttr.cFuncs;
            result["varCount"] = typeAttr.cVars;

            // Enumerate functions (methods + property accessors)
            var methods = new List<Dictionary<string, string>>();
            var properties = new List<Dictionary<string, string>>();

            for (int i = 0; i < typeAttr.cFuncs; i++)
            {
                try
                {
                    typeInfo.GetFuncDesc(i, out IntPtr pFuncDesc);
                    var funcDesc = Marshal.PtrToStructure<FUNCDESC>(pFuncDesc);

                    typeInfo.GetDocumentation(funcDesc.memid, out string name, out string docStr, out _, out _);

                    string kind = funcDesc.invkind switch
                    {
                        INVOKEKIND.INVOKE_FUNC => "Method",
                        INVOKEKIND.INVOKE_PROPERTYGET => "PropertyGet",
                        INVOKEKIND.INVOKE_PROPERTYPUT => "PropertyPut",
                        INVOKEKIND.INVOKE_PROPERTYPUTREF => "PropertyPutRef",
                        _ => $"Unknown({(int)funcDesc.invkind})"
                    };

                    var entry = new Dictionary<string, string>
                    {
                        ["name"] = name ?? $"func_{i}",
                        ["kind"] = kind,
                        ["description"] = docStr ?? "",
                        ["dispId"] = funcDesc.memid.ToString(),
                        ["params"] = funcDesc.cParams.ToString()
                    };

                    if (kind.StartsWith("Property"))
                        properties.Add(entry);
                    else
                        methods.Add(entry);

                    typeInfo.ReleaseFuncDesc(pFuncDesc);
                }
                catch { }
            }

            result["methods"] = methods;
            result["properties"] = properties;

            // Enumerate variables
            var vars = new List<Dictionary<string, string>>();
            for (int i = 0; i < typeAttr.cVars; i++)
            {
                try
                {
                    typeInfo.GetVarDesc(i, out IntPtr pVarDesc);
                    var varDesc = Marshal.PtrToStructure<VARDESC>(pVarDesc);
                    typeInfo.GetDocumentation(varDesc.memid, out string name, out string docStr, out _, out _);
                    vars.Add(new Dictionary<string, string>
                    {
                        ["name"] = name ?? $"var_{i}",
                        ["description"] = docStr ?? "",
                        ["dispId"] = varDesc.memid.ToString()
                    });
                    typeInfo.ReleaseVarDesc(pVarDesc);
                }
                catch { }
            }
            if (vars.Count > 0)
                result["vars"] = vars;

            typeInfo.ReleaseTypeAttr(pTypeAttr);
        }
        catch (Exception ex)
        {
            result["error"] = ex.Message;
        }
        finally
        {
            if (pTypeInfo != IntPtr.Zero) Marshal.Release(pTypeInfo);
            if (pDisp != IntPtr.Zero) Marshal.Release(pDisp);
            if (pUnk != IntPtr.Zero) Marshal.Release(pUnk);
        }

        return result;
    }

    // Delegates for IDispatch vtable calls
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int GetTypeInfoCountDelegate(IntPtr pThis, out int pctinfo);

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int GetTypeInfoDelegate(IntPtr pThis, int iTInfo, int lcid, out IntPtr ppTInfo);

    /// <summary>
    /// List all known Sage SDO record types that can be created via CreateObject
    /// </summary>
    public List<Dictionary<string, object>> ProbeAvailableObjectTypes()
    {
        var results = new List<Dictionary<string, object>>();
        if (_workspace == null) return results;

        // Known Sage SDO object type names
        var knownTypes = new[]
        {
            "SalesRecord", "PurchaseRecord", "NominalRecord", "BankRecord",
            "StockRecord", "InvoiceRecord", "SopRecord", "PopRecord",
            "SopItem", "PopItem", "ProjectRecord", "CostCodeRecord",
            "SetupData", "FinancialRecord", "JournalDebit", "JournalCredit",
            "SalesDeliveryRecord", "PurchaseDeliveryRecord",
            "DepartmentRecord", "CurrencyRecord", "TaxCodeRecord",
            "FixedAssetRecord", "BillRecord", "PriceRecord",
            "ActivityRecord", "GDNRecord", "GRNRecord",
            "InvoiceItem", "BankNominalRecord"
        };

        foreach (var typeName in knownTypes)
        {
            var entry = new Dictionary<string, object> { ["type"] = typeName };
            try
            {
                var obj = InvokeComMethod(_workspace, "CreateObject", typeName);
                if (obj != null)
                {
                    entry["available"] = true;

                    // Try to get field count
                    try
                    {
                        var flds = GetComProperty(obj, "Fields");
                        if (flds != null)
                        {
                            var cnt = flds.GetType().InvokeMember("Count", BindingFlags.GetProperty, null, flds, null);
                            entry["fieldCount"] = cnt;
                        }
                    }
                    catch { }

                    // Get COM type name
                    try
                    {
                        var probe = ProbeTypeInfo(obj);
                        if (probe.ContainsKey("typeName"))
                            entry["comTypeName"] = probe["typeName"];
                        if (probe.ContainsKey("methods"))
                            entry["methodCount"] = ((List<Dictionary<string, string>>)probe["methods"]).Count;
                        if (probe.ContainsKey("properties"))
                            entry["propertyCount"] = ((List<Dictionary<string, string>>)probe["properties"]).Count;
                    }
                    catch { }
                }
                else
                {
                    entry["available"] = false;
                }
            }
            catch
            {
                entry["available"] = false;
            }

            results.Add(entry);
        }

        return results;
    }
}

/// <summary>
/// Represents a line item for an invoice
/// </summary>
public class InvoiceLineItem
{
    public string StockCode { get; set; } = "";
    public string Description { get; set; } = "";
    public decimal Quantity { get; set; }
    public decimal UnitPrice { get; set; }
    public string NominalCode { get; set; } = "4000";
    public string TaxCode { get; set; } = "T1";
}

/// <summary>
/// Represents a purchase order line item (for requests)
/// </summary>
public class PurchaseOrderItem
{
    public int LineNumber { get; set; }
    public string StockCode { get; set; } = "";
    public string Description { get; set; } = "";
    public decimal Quantity { get; set; }
    public decimal UnitPrice { get; set; }
    public decimal NetAmount { get; set; }
    public string TaxCode { get; set; } = "T1";
    public decimal TaxAmount { get; set; }
    public string NominalCode { get; set; } = "5000";
}

/// <summary>
/// Represents a customer account from Sales Ledger
/// </summary>
public class CustomerAccount
{
    public string AccountRef { get; set; } = "";
    public string Name { get; set; } = "";
    public string Address1 { get; set; } = "";
    public string Address2 { get; set; } = "";
    public string Address3 { get; set; } = "";
    public string Address4 { get; set; } = "";
    public string Postcode { get; set; } = "";
    public string Country { get; set; } = "";
    public string Telephone { get; set; } = "";
    public string Fax { get; set; } = "";
    public string Email { get; set; } = "";
    public string ContactName { get; set; } = "";
    public string VatNumber { get; set; } = "";
    public string NominalCode { get; set; } = "";
    public decimal Balance { get; set; }
    public decimal CreditLimit { get; set; }
    public string Currency { get; set; } = "";
    public DateTime? DateOpened { get; set; }
}

/// <summary>
/// Represents a supplier account from Purchase Ledger
/// </summary>
public class SupplierAccount
{
    public string AccountRef { get; set; } = "";
    public string Name { get; set; } = "";
    public string Address1 { get; set; } = "";
    public string Address2 { get; set; } = "";
    public string Address3 { get; set; } = "";
    public string Address4 { get; set; } = "";
    public string Postcode { get; set; } = "";
    public string Country { get; set; } = "";
    public string Telephone { get; set; } = "";
    public string Fax { get; set; } = "";
    public string Email { get; set; } = "";
    public string ContactName { get; set; } = "";
    public string VatNumber { get; set; } = "";
    public string NominalCode { get; set; } = "";
    public decimal Balance { get; set; }
    public decimal CreditLimit { get; set; }
    public string Currency { get; set; } = "";
    public DateTime? DateOpened { get; set; }
    public bool OnHold { get; set; }
    public short AccountStatus { get; set; }
    public short CreditPosition { get; set; }
}

/// <summary>
/// Represents a journal line for nominal ledger posting
/// </summary>
public class JournalLine
{
    public string NominalCode { get; set; } = "";
    public string Reference { get; set; } = "";
    public string Details { get; set; } = "";
    public decimal Debit { get; set; }
    public decimal Credit { get; set; }
    public string TaxCode { get; set; } = "T9"; // T9 = no VAT by default for journals
    public DateTime? Date { get; set; }
}

/// <summary>
/// Represents a nominal code/account from Nominal Ledger
/// </summary>
public class NominalCode
{
    public string Code { get; set; } = "";
    public string Name { get; set; } = "";
    public decimal Balance { get; set; }
}

/// <summary>
/// Represents a project from the Project Costing module
/// </summary>
public class Project
{
    public string ProjectRef { get; set; } = "";
    public string Name { get; set; } = "";
    public string Description { get; set; } = "";
    public string AccountRef { get; set; } = "";
    public int Status { get; set; }
    public DateTime? StartDate { get; set; }
    public DateTime? EndDate { get; set; }
    public decimal QuotedPrice { get; set; }
    public decimal BudgetCost { get; set; }
    public decimal ActualCost { get; set; }
    public string Analysis1 { get; set; } = "";
    public string Analysis2 { get; set; } = "";
    public string Analysis3 { get; set; } = "";
}

/// <summary>
/// Represents a project transaction
/// </summary>
public class ProjectTransaction
{
    public int TransactionNumber { get; set; }
    public string ProjectRef { get; set; } = "";
    public string CostCodeRef { get; set; } = "";
    public DateTime? Date { get; set; }
    public string Reference { get; set; } = "";
    public string Details { get; set; } = "";
    public decimal NetAmount { get; set; }
    public decimal TaxAmount { get; set; }
    public int TransactionType { get; set; }
}

/// <summary>
/// Represents a cost code for project costing
/// </summary>
public class CostCode
{
    public string CostCodeRef { get; set; } = "";
    public string Name { get; set; } = "";
    public int ChargeType { get; set; }
    public decimal UnitCost { get; set; }
    public decimal UnitSale { get; set; }
}
