using System.Data;
using System.Net.Mail;
using ClosedXML.Excel;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using SalesData.Api.Contracts;
using SalesData.Api.Domain;
using SalesData.Api.Infrastructure;

namespace SalesData.Api.Services;

public sealed class CustomerService(AppDbContext db) : ICustomerService
{
    private static readonly HashSet<string> ValidCustomerCategories = new(StringComparer.OrdinalIgnoreCase)
        { "CORPORATE", "LAWFIRM", "LAW FIRM", "UNIVERSITY", "PCT", "INDIVIDUAL", "MSME" };
    private static readonly string[] CustomerImportHeaders =
        ["*CompanyName", "*ContactPerson", "ContactNo1", "*Email", "*CountryCode", "*Country", "ContactNo2", "ContactNo3", "State", "City", "*Category"];

    public async Task<PagedResult<CustomerResponse>> SearchAsync(
        string? search,
        string? companyName,
        string? email,
        string? category,
        string? country,
        bool showAll,
        int page,
        int pageSize,
        CancellationToken ct)
    {
        page = Math.Max(page, 1);
        pageSize = Math.Clamp(pageSize, 1, 200);

        var query = db.Customers.AsNoTracking();

        if (!string.IsNullOrWhiteSpace(search))
        {
            var term = search.Trim().ToUpperInvariant();
            query = query.Where(x =>
                x.CompanyName.ToUpper().Contains(term) ||
                x.CustomerEmail.ToUpper().Contains(term) ||
                x.ContactPerson.ToUpper().Contains(term));
        }

        if (!string.IsNullOrWhiteSpace(companyName))
        {
            var companyTerm = companyName.Trim().ToUpperInvariant();
            query = query.Where(x => x.CompanyName.ToUpper().Contains(companyTerm));
        }

        if (!string.IsNullOrWhiteSpace(email))
        {
            var emailTerm = email.Trim().ToUpperInvariant();
            query = query.Where(x => x.CustomerEmail.ToUpper().Contains(emailTerm));
        }

        if (!string.IsNullOrWhiteSpace(category))
        {
            var categoryTerm = category.Trim().ToUpperInvariant();
            query = query.Where(x => x.Category != null && x.Category.ToUpper() == categoryTerm);
        }

        if (!string.IsNullOrWhiteSpace(country))
        {
            var countryTerm = country.Trim().ToUpperInvariant();
            query = query.Where(x => x.Country.ToUpper() == countryTerm);
        }

        var total = await query.CountAsync(ct);
        var ordered = query.OrderByDescending(x => x.CreatedOn).ThenByDescending(x => x.Id);

        if (showAll)
        {
            var allItems = await ordered.Select(x => ToResponse(x)).ToListAsync(ct);
            return new PagedResult<CustomerResponse>(allItems, 1, Math.Max(total, 1), total);
        }

        var items = await ordered.Skip((page - 1) * pageSize).Take(pageSize)
            .Select(x => ToResponse(x)).ToListAsync(ct);
        return new PagedResult<CustomerResponse>(items, page, pageSize, total);
    }

    public Task<CustomerResponse?> GetByIdAsync(int id, CancellationToken ct) =>
        db.Customers.AsNoTracking().Where(x => x.Id == id).Select(x => ToResponse(x)).SingleOrDefaultAsync(ct);

    public async Task<CustomerResponse> CreateAsync(CustomerRequest request, CancellationToken ct)
    {
        var normalized = Normalize(request);
        Validate(normalized);
        await using var transaction = await db.Database.BeginTransactionAsync(IsolationLevel.Serializable, ct);
        await EnsureUniqueAsync(normalized.CustomerEmail, normalized.CompanyName, null, ct);
        var now = DateTime.UtcNow;
        var customer = new Customer
        {
            CompanyName = normalized.CompanyName,
            CustomerEmail = normalized.CustomerEmail, EmailDomain = GetDomain(normalized.CustomerEmail),
            ContactPerson = normalized.ContactPerson, CustomerContactNumber1 = normalized.CustomerContactNumber1,
            CustomerContactNumber2 = normalized.CustomerContactNumber2, CustomerContactNumber3 = normalized.CustomerContactNumber3,
            CountryCode = normalized.CountryCode, Country = normalized.Country, State = normalized.State,
            City = normalized.City, Category = normalized.Category, CreatedBy = normalized.Actor,
            CreatedOn = now, ModifiedBy = normalized.Actor, ModifiedOn = now
        };
        db.Customers.Add(customer);
        await SaveChangesAsync(ct);
        await transaction.CommitAsync(ct);
        return ToResponse(customer);
    }

    public async Task<CustomerResponse?> UpdateAsync(int id, CustomerRequest request, CancellationToken ct)
    {
        var customer = await db.Customers.SingleOrDefaultAsync(x => x.Id == id, ct);
        if (customer is null) return null;
        var normalized = Normalize(request);
        Validate(normalized);
        await using var transaction = await db.Database.BeginTransactionAsync(IsolationLevel.Serializable, ct);
        await EnsureUniqueAsync(normalized.CustomerEmail, normalized.CompanyName, id, ct);
        customer.CompanyName = normalized.CompanyName;
        customer.CustomerEmail = normalized.CustomerEmail; customer.EmailDomain = GetDomain(normalized.CustomerEmail);
        customer.ContactPerson = normalized.ContactPerson; customer.CustomerContactNumber1 = normalized.CustomerContactNumber1;
        customer.CustomerContactNumber2 = normalized.CustomerContactNumber2; customer.CustomerContactNumber3 = normalized.CustomerContactNumber3;
        customer.CountryCode = normalized.CountryCode; customer.Country = normalized.Country; customer.State = normalized.State;
        customer.City = normalized.City; customer.Category = normalized.Category; customer.ModifiedBy = normalized.Actor;
        customer.ModifiedOn = DateTime.UtcNow;
        await SaveChangesAsync(ct);
        await transaction.CommitAsync(ct);
        return ToResponse(customer);
    }

    public async Task<bool> DeleteAsync(int id, CancellationToken ct)
    {
        var customer = await db.Customers.SingleOrDefaultAsync(x => x.Id == id, ct);
        if (customer is null) return false;
        db.Customers.Remove(customer);
        await db.SaveChangesAsync(ct);
        return true;
    }

    public async Task<ImportResult> ImportAsync(Stream excel, string actor, CancellationToken ct)
    {
        using var workbook = OpenImportWorkbook(excel);
        IXLWorksheet sheet;
        try
        {
            sheet = workbook.Worksheet(1);
        }
        catch (Exception ex)
        {
            throw new CustomerImportFileException("The Excel workbook does not contain a readable worksheet.", ex);
        }

        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;
        var errors = new List<ImportError>();
        var candidates = new List<Customer>();
        if (lastRow < 3)
            return new ImportResult(0, 1,
                [new(0, "", "", null, "No customer data found. Keep row 1 as headers, row 2 as the example, and enter data from row 3.", "Customer data", "No rows from row 3 onward")]);

        var columnMap = BuildImportColumnMap(sheet);
        var missingHeaders = CustomerImportHeaders
            .Where(header => !columnMap.ContainsKey(NormalizeHeader(header)))
            .ToArray();
        if (missingHeaders.Length > 0)
            return new ImportResult(0, 1,
                [new(1, "", "", null, $"Template columns do not match. Missing column(s): {string.Join(", ", missingHeaders)}. Download and use the latest Customer Master template.", "Template columns", string.Join(", ", missingHeaders))]);

        string Cell(int row, string header) =>
            sheet.Cell(row, columnMap[NormalizeHeader(header)]).GetString().Trim();

        var validRows = new List<CustomerImportRow>();

        for (var row = 3; row <= lastRow; row++)
        {
            var company = NormalizeCompanyName(Cell(row, "*CompanyName"));
            var contact = Cell(row, "*ContactPerson");
            var phone1 = Cell(row, "ContactNo1");
            var email = Cell(row, "*Email").ToLowerInvariant();
            var countryCode = Cell(row, "*CountryCode");
            var country = Cell(row, "*Country").ToUpperInvariant();
            var phone2 = Cell(row, "ContactNo2");
            var phone3 = Cell(row, "ContactNo3");
            var state = Cell(row, "State").ToUpperInvariant();
            var city = Cell(row, "City").ToUpperInvariant();
            var category = Cell(row, "*Category").ToUpperInvariant();

            if (new[] { company, contact, phone1, email, countryCode, country, phone2, phone3, state, city, category }
                .All(string.IsNullOrWhiteSpace))
                continue;

            var rowErrors = ValidateImportRow(company, contact, phone1, email, countryCode, country, phone2, phone3, state, city, category);
            if (rowErrors.Count > 0)
            {
                errors.AddRange(rowErrors.Select(issue =>
                    new ImportError(row, company, email, NullIfEmpty(phone1), issue.Message, issue.Field, issue.InvalidValue)));
                continue;
            }

            validRows.Add(new(row, company, contact, phone1, email, countryCode, country, phone2, phone3, state, city, category));
        }

        if (validRows.Count == 0)
            return new ImportResult(0, CountRejectedRows(errors), errors);

        await using var transaction = await db.Database.BeginTransactionAsync(IsolationLevel.Serializable, ct);
        var commonDomains = (await db.CommonDomains.AsNoTracking().Select(x => x.DomainName.ToLower()).ToListAsync(ct)).ToHashSet();
        var existingCustomers = await db.Customers.AsNoTracking().Select(x => new { x.CustomerEmail, x.CompanyName }).ToListAsync(ct);
        var existingProspects = await db.CleanProspects.AsNoTracking().Select(x => new { x.CustomerEmail, x.CompanyName }).ToListAsync(ct);
        var customerEmails = existingCustomers
            .Select(x => x.CustomerEmail.Trim().ToLowerInvariant())
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var customerCompanies = existingCustomers
            .Select(x => NormalizeCompanyName(x.CompanyName))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var prospectEmails = existingProspects
            .Where(x => !string.IsNullOrWhiteSpace(x.CustomerEmail))
            .Select(x => x.CustomerEmail!.Trim().ToLowerInvariant())
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var prospectCompanies = existingProspects
            .Where(x => !string.IsNullOrWhiteSpace(x.CompanyName))
            .Select(x => NormalizeCompanyName(x.CompanyName!))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var acceptedEmailRows = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var acceptedCompanyRows = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var actorName = actor.Trim();
        var now = DateTime.UtcNow;

        foreach (var row in validRows)
        {
            var duplicateErrors = new List<ImportValidationIssue>();
            if (customerEmails.Contains(row.Email))
                duplicateErrors.Add(new("Email", row.Email, $"Email '{row.Email}' already exists in Customer Master"));
            if (customerCompanies.Contains(row.Company))
                duplicateErrors.Add(new("CompanyName", row.Company, $"Company '{row.Company}' already exists in Customer Master"));
            if (prospectEmails.Contains(row.Email))
                duplicateErrors.Add(new("Email", row.Email, $"Email '{row.Email}' already exists in Sales Clean Prospects"));
            if (prospectCompanies.Contains(row.Company))
                duplicateErrors.Add(new("CompanyName", row.Company, $"Company '{row.Company}' already exists in Sales Clean Prospects"));
            if (acceptedEmailRows.TryGetValue(row.Email, out var emailRow))
                duplicateErrors.Add(new("Email", row.Email, $"Duplicate email in this Excel file; first accepted at row {emailRow}"));
            if (acceptedCompanyRows.TryGetValue(row.Company, out var companyRow))
                duplicateErrors.Add(new("CompanyName", row.Company, $"Duplicate company in this Excel file; first accepted at row {companyRow}"));

            if (duplicateErrors.Count > 0)
            {
                errors.AddRange(duplicateErrors.Select(issue =>
                    new ImportError(row.ExcelRow, row.Company, row.Email, NullIfEmpty(row.Phone1), issue.Message, issue.Field, issue.InvalidValue)));
                continue;
            }

            var domain = GetDomain(row.Email);
            candidates.Add(new Customer
            {
                CompanyName = row.Company,
                CustomerEmail = row.Email,
                EmailDomain = commonDomains.Contains(domain) ? "-" : domain,
                ContactPerson = row.Contact,
                CustomerContactNumber1 = NullIfEmpty(row.Phone1),
                CustomerContactNumber2 = NullIfEmpty(row.Phone2),
                CustomerContactNumber3 = NullIfEmpty(row.Phone3),
                CountryCode = row.CountryCode,
                Country = row.Country,
                State = NullIfEmpty(row.State),
                City = NullIfEmpty(row.City),
                Category = row.Category,
                CreatedBy = actorName,
                CreatedOn = now,
                ModifiedBy = actorName,
                ModifiedOn = now
            });
            acceptedEmailRows.Add(row.Email, row.ExcelRow);
            acceptedCompanyRows.Add(row.Company, row.ExcelRow);
        }

        if (candidates.Count > 0) { db.Customers.AddRange(candidates); await SaveChangesAsync(ct); }
        await transaction.CommitAsync(ct);
        return new ImportResult(candidates.Count, CountRejectedRows(errors), errors);
    }

    public byte[] BuildTemplate()
    {
        using var workbook = new XLWorkbook();
        workbook.Style.Font.FontName = "Aptos";
        workbook.Style.Font.FontSize = 10;
        var sheet = workbook.Worksheets.Add("CustomerTemplate");
        string[] examples = ["Ennoble IP", "Rajnish Sir", "9819068333", "contact@ennobleip.com", "+91", "INDIA", "", "", "DELHI", "NEW DELHI", "CORPORATE"];
        for (var col = 1; col <= CustomerImportHeaders.Length; col++)
        {
            sheet.Cell(1, col).Value = CustomerImportHeaders[col - 1];
            sheet.Cell(2, col).Value = examples[col - 1];
        }

        var navy = XLColor.FromHtml("#285473");
        var paleBlue = XLColor.FromHtml("#E7F1F7");
        var line = XLColor.FromHtml("#B9CEDA");
        var header = sheet.Range("A1:K1");
        header.Style.Font.Bold = true;
        header.Style.Font.FontColor = XLColor.White;
        header.Style.Font.FontSize = 11;
        header.Style.Fill.BackgroundColor = navy;
        header.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        header.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        header.Style.Border.BottomBorder = XLBorderStyleValues.Medium;
        header.Style.Border.BottomBorderColor = XLColor.FromHtml("#D8AB54");

        var example = sheet.Range("A2:K2");
        example.Style.Fill.BackgroundColor = paleBlue;
        example.Style.Font.FontColor = XLColor.FromHtml("#536677");
        example.Style.Font.Italic = true;
        example.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        example.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
        example.Style.Border.BottomBorderColor = line;

        sheet.Row(1).Height = 28;
        sheet.Row(2).Height = 24;
        sheet.Column(1).Width = 32;
        sheet.Column(2).Width = 24;
        sheet.Column(3).Width = 18;
        sheet.Column(4).Width = 34;
        sheet.Column(5).Width = 14;
        sheet.Column(6).Width = 18;
        sheet.Column(7).Width = 18;
        sheet.Column(8).Width = 18;
        sheet.Column(9).Width = 18;
        sheet.Column(10).Width = 20;
        sheet.Column(11).Width = 20;
        sheet.Range("C2:C5000").Style.NumberFormat.Format = "@";
        sheet.Range("E2:E5000").Style.NumberFormat.Format = "@";
        sheet.Range("G2:H5000").Style.NumberFormat.Format = "@";
        sheet.SheetView.FreezeRows(1);
        sheet.Range("A1:K5000").SetAutoFilter();
        sheet.TabColor = navy;

        var categoryValidation = sheet.Range("K3:K5000").CreateDataValidation();
        categoryValidation.List("\"CORPORATE,LAWFIRM,LAW FIRM,UNIVERSITY,PCT,INDIVIDUAL,MSME\"");
        categoryValidation.ErrorTitle = "Invalid category";
        categoryValidation.ErrorMessage = "Select a category from the dropdown list.";
        categoryValidation.ShowErrorMessage = true;

        var guide = workbook.Worksheets.Add("Instructions");
        guide.Range("A1:F2").Merge();
        guide.Cell("A1").Value = "Customer Master Import Guide";
        guide.Cell("A1").Style.Font.Bold = true;
        guide.Cell("A1").Style.Font.FontSize = 18;
        guide.Cell("A1").Style.Font.FontColor = XLColor.White;
        guide.Cell("A1").Style.Fill.BackgroundColor = navy;
        guide.Cell("A1").Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        guide.Cell("A4").Value = "Before you upload";
        guide.Cell("A4").Style.Font.Bold = true;
        guide.Cell("A4").Style.Font.FontSize = 13;
        guide.Cell("A4").Style.Font.FontColor = navy;
        string[] notes =
        [
            "1. Keep the CustomerTemplate sheet name and header names unchanged.",
            "2. Start entering customer data from row 3; row 2 is an example only.",
            "3. Headers marked with * are mandatory.",
            "4. Phone fields must contain digits only; keep the country code separate.",
            "5. Allowed categories: CORPORATE, LAWFIRM, LAW FIRM, UNIVERSITY, PCT, INDIVIDUAL, MSME.",
            "6. Save the completed file as .xlsx; the example row is ignored during import."
        ];
        for (var index = 0; index < notes.Length; index++) guide.Cell(6 + index, 1).Value = notes[index];
        guide.Range("A6:F11").Style.Fill.BackgroundColor = paleBlue;
        guide.Range("A6:F11").Style.Font.FontColor = XLColor.FromHtml("#3E5668");
        guide.Range("A6:F11").Style.Alignment.WrapText = true;
        guide.Range("A6:F11").Style.Border.BottomBorder = XLBorderStyleValues.Thin;
        guide.Range("A6:F11").Style.Border.BottomBorderColor = XLColor.White;
        guide.Column(1).Width = 78;
        guide.Columns(2, 6).Width = 4;
        guide.Rows(6, 11).Height = 25;
        guide.TabColor = XLColor.FromHtml("#D8AB54");

        using var output = new MemoryStream(); workbook.SaveAs(output); return output.ToArray();
    }

    public async Task<byte[]> ExportAsync(string? companyName, string? email, string? category, string? country, CancellationToken ct)
    {
        var result = await SearchAsync(null, companyName, email, category, country, true, 1, 200, ct);
        using var workbook = new XLWorkbook();
        var sheet = workbook.Worksheets.Add("Customer Master");
        string[] headers = ["Company Name", "Contact Person", "Email", "Country Code", "Contact No. 1", "Contact No. 2", "Contact No. 3", "Country", "State", "City", "Category", "Created By", "Created On"];
        for (var col = 1; col <= headers.Length; col++) sheet.Cell(1, col).Value = headers[col - 1];

        var row = 2;
        foreach (var customer in result.Items)
        {
            sheet.Cell(row, 1).Value = customer.CompanyName;
            sheet.Cell(row, 2).Value = customer.ContactPerson;
            sheet.Cell(row, 3).Value = customer.CustomerEmail;
            sheet.Cell(row, 4).Value = customer.CountryCode;
            sheet.Cell(row, 5).Value = customer.CustomerContactNumber1 ?? "";
            sheet.Cell(row, 6).Value = customer.CustomerContactNumber2 ?? "";
            sheet.Cell(row, 7).Value = customer.CustomerContactNumber3 ?? "";
            sheet.Cell(row, 8).Value = customer.Country;
            sheet.Cell(row, 9).Value = customer.State ?? "";
            sheet.Cell(row, 10).Value = customer.City ?? "";
            sheet.Cell(row, 11).Value = customer.Category ?? "";
            sheet.Cell(row, 12).Value = customer.CreatedBy ?? "";
            if (customer.CreatedOn.HasValue)
            {
                sheet.Cell(row, 13).Value = customer.CreatedOn.Value;
                sheet.Cell(row, 13).Style.DateFormat.Format = "dd-MM-yyyy";
            }
            row++;
        }

        var lastRow = Math.Max(1, row - 1);
        var navy = XLColor.FromHtml("#285473");
        var paleBlue = XLColor.FromHtml("#EDF4F8");
        var border = XLColor.FromHtml("#CAD8E1");
        var header = sheet.Range(1, 1, 1, headers.Length);
        header.Style.Font.Bold = true;
        header.Style.Font.FontColor = XLColor.White;
        header.Style.Font.FontSize = 11;
        header.Style.Fill.BackgroundColor = navy;
        header.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        header.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        header.Style.Border.BottomBorder = XLBorderStyleValues.Medium;
        header.Style.Border.BottomBorderColor = XLColor.FromHtml("#D8AB54");
        sheet.Row(1).Height = 28;

        for (var dataRow = 2; dataRow <= lastRow; dataRow++)
        {
            if (dataRow % 2 == 0) sheet.Range(dataRow, 1, dataRow, headers.Length).Style.Fill.BackgroundColor = paleBlue;
            sheet.Range(dataRow, 1, dataRow, headers.Length).Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            sheet.Range(dataRow, 1, dataRow, headers.Length).Style.Border.BottomBorderColor = border;
            sheet.Row(dataRow).Height = 23;
        }

        sheet.Column(1).Width = 34;
        sheet.Column(2).Width = 25;
        sheet.Column(3).Width = 34;
        sheet.Column(4).Width = 14;
        sheet.Columns(5, 7).Width = 18;
        sheet.Columns(8, 11).Width = 18;
        sheet.Column(12).Width = 22;
        sheet.Column(13).Width = 16;
        if (lastRow >= 2) sheet.Range(2, 4, lastRow, 7).Style.NumberFormat.Format = "@";
        sheet.SheetView.FreezeRows(1);
        sheet.Range(1, 1, lastRow, headers.Length).SetAutoFilter();
        sheet.TabColor = navy;

        using var output = new MemoryStream();
        workbook.SaveAs(output);
        return output.ToArray();
    }

    private async Task EnsureUniqueAsync(string email, string company, int? excludedId, CancellationToken ct)
    {
        var customerExists = await db.Customers.AnyAsync(x => x.Id != excludedId &&
            (x.CustomerEmail.ToLower() == email ||
             x.CompanyName.Trim().ToUpper()
                 .Replace("  ", " ").Replace("  ", " ").Replace("  ", " ").Replace("  ", " ") == company), ct);
        var prospectExists = await db.CleanProspects.AnyAsync(x =>
            (x.CustomerEmail != null && x.CustomerEmail.ToLower() == email) ||
            (x.CompanyName != null && x.CompanyName.Trim().ToUpper()
                .Replace("  ", " ").Replace("  ", " ").Replace("  ", " ").Replace("  ", " ") == company), ct);
        if (customerExists || prospectExists)
            throw new CustomerConflictException("Customer email or company already exists in customer/prospect data.");
    }

    private static CustomerRequest Normalize(CustomerRequest x) => x with { CompanyName = NormalizeCompanyName(x.CompanyName), CustomerEmail = x.CustomerEmail.Trim().ToLowerInvariant(), ContactPerson = x.ContactPerson.Trim(), CountryCode = x.CountryCode.Trim(), Country = x.Country.Trim().ToUpperInvariant(), State = NullIfEmpty(x.State)?.ToUpperInvariant(), City = NullIfEmpty(x.City)?.ToUpperInvariant(), Category = x.Category.Trim().ToUpperInvariant(), Actor = x.Actor.Trim(), CustomerContactNumber1 = NullIfEmpty(x.CustomerContactNumber1), CustomerContactNumber2 = NullIfEmpty(x.CustomerContactNumber2), CustomerContactNumber3 = NullIfEmpty(x.CustomerContactNumber3) };
    private static void Validate(CustomerRequest x)
    {
        if (new[] { x.CompanyName, x.CustomerEmail, x.ContactPerson, x.CountryCode, x.Country, x.Category, x.Actor }.Any(string.IsNullOrWhiteSpace))
            throw new CustomerValidationException("All mandatory customer fields are required.");
        if (!IsValidEmail(x.CustomerEmail))
            throw new CustomerValidationException("Customer email format is invalid.");
        if (new[] { x.CustomerContactNumber1, x.CustomerContactNumber2, x.CustomerContactNumber3 }.Any(value => !IsValidPhone(value)))
            throw new CustomerValidationException("Phone numbers can contain digits only.");
        if (!ValidCustomerCategories.Contains(x.Category))
            throw new CustomerValidationException("Category does not exist. Allowed categories: CORPORATE, LAWFIRM, LAW FIRM, UNIVERSITY, PCT, INDIVIDUAL, MSME.");
        if (x.CompanyName.Length > 100 || x.CustomerEmail.Length > 100 ||
            x.ContactPerson.Length > 100 || x.CountryCode.Length > 10 || x.Country.Length > 50 ||
            (x.State?.Length ?? 0) > 50 || (x.City?.Length ?? 0) > 50 || x.Category.Length > 50 ||
            x.Actor.Length > 100 || new[] { x.CustomerContactNumber1, x.CustomerContactNumber2, x.CustomerContactNumber3 }.Any(value => (value?.Length ?? 0) > 30))
            throw new CustomerValidationException("One or more customer fields exceed the allowed length.");
    }
    private static XLWorkbook OpenImportWorkbook(Stream excel)
    {
        try
        {
            return new XLWorkbook(excel);
        }
        catch (Exception ex)
        {
            throw new CustomerImportFileException("The selected file is not a valid or readable .xlsx workbook. Download the latest template and try again.", ex);
        }
    }

    private static List<ImportValidationIssue> ValidateImportRow(
        string company, string contact, string phone1, string email, string countryCode,
        string country, string phone2, string phone3, string state, string city, string category)
    {
        var errors = new List<ImportValidationIssue>();
        var requiredFields = new (string Name, string Value)[]
        {
            ("CompanyName", company),
            ("ContactPerson", contact),
            ("Email", email),
            ("CountryCode", countryCode),
            ("Country", country),
            ("Category", category)
        };
        var missingFields = requiredFields
            .Where(field => string.IsNullOrWhiteSpace(field.Value))
            .Select(field => field.Name)
            .ToArray();
        if (missingFields.Length > 0)
            errors.Add(new("Required fields", string.Join(", ", missingFields), $"Missing mandatory field(s): {string.Join(", ", missingFields)}"));

        if (!string.IsNullOrWhiteSpace(email) && !IsValidEmail(email))
            errors.Add(new("Email", email, $"Email '{email}' is not in a valid format"));

        AddPhoneError(phone1, "ContactNo1", errors);
        AddPhoneError(phone2, "ContactNo2", errors);
        AddPhoneError(phone3, "ContactNo3", errors);

        if (!string.IsNullOrWhiteSpace(category) && !ValidCustomerCategories.Contains(category))
            errors.Add(new("Category", category, $"Category '{category}' does not exist. Allowed: CORPORATE, LAWFIRM, LAW FIRM, UNIVERSITY, PCT, INDIVIDUAL, MSME"));

        AddLengthError(company, "CompanyName", 100, errors);
        AddLengthError(contact, "ContactPerson", 100, errors);
        AddLengthError(email, "Email", 100, errors);
        AddLengthError(countryCode, "CountryCode", 10, errors);
        AddLengthError(country, "Country", 50, errors);
        AddLengthError(phone1, "ContactNo1", 30, errors);
        AddLengthError(phone2, "ContactNo2", 30, errors);
        AddLengthError(phone3, "ContactNo3", 30, errors);
        AddLengthError(state, "State", 50, errors);
        AddLengthError(city, "City", 50, errors);

        return errors;
    }

    private static void AddPhoneError(string value, string fieldName, ICollection<ImportValidationIssue> errors)
    {
        if (!IsValidPhone(value))
            errors.Add(new(fieldName, value, $"{fieldName} must contain digits only; received '{value}'"));
    }

    private static void AddLengthError(string value, string fieldName, int maximumLength, ICollection<ImportValidationIssue> errors)
    {
        if (value.Length > maximumLength)
            errors.Add(new(fieldName, value, $"{fieldName} exceeds {maximumLength} characters (received {value.Length})"));
    }

    private static int CountRejectedRows(IEnumerable<ImportError> errors) =>
        errors.Select(error => error.ExcelRow).Distinct().Count();
    private async Task SaveChangesAsync(CancellationToken ct)
    {
        try
        {
            await db.SaveChangesAsync(ct);
        }
        catch (DbUpdateException ex) when (ex.InnerException is SqlException { Number: 2601 or 2627 })
        {
            throw new CustomerConflictException("Customer email or company already exists.");
        }
    }
    private static bool IsValidEmail(string email) { try { var value = new MailAddress(email); return value.Address == email && value.Host.Contains('.'); } catch { return false; } }
    private static bool IsValidPhone(string? value) => string.IsNullOrWhiteSpace(value) || value.All(char.IsDigit);
    private static Dictionary<string, int> BuildImportColumnMap(IXLWorksheet sheet)
    {
        var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var lastColumn = sheet.LastColumnUsed()?.ColumnNumber() ?? 0;
        for (var column = 1; column <= lastColumn; column++)
        {
            var header = NormalizeHeader(sheet.Cell(1, column).GetString());
            if (header.Length > 0 && !columns.ContainsKey(header))
                columns.Add(header, column);
        }
        return columns;
    }
    private static string NormalizeHeader(string value) => new(value.Trim().TrimStart('*').Where(char.IsLetterOrDigit).Select(char.ToUpperInvariant).ToArray());
    private static string NormalizeCompanyName(string value) =>
        string.Join(' ', value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)).ToUpperInvariant();
    private static string GetDomain(string email) => email[(email.LastIndexOf('@') + 1)..].ToLowerInvariant();
    private static string? NullIfEmpty(string? value) => string.IsNullOrWhiteSpace(value) ? null : value.Trim();
    private static CustomerResponse ToResponse(Customer x) => new(x.Id, x.CompanyName, x.CustomerEmail, x.EmailDomain, x.ContactPerson, x.CustomerContactNumber1, x.CustomerContactNumber2, x.CustomerContactNumber3, x.CountryCode, x.Country, x.State, x.City, x.Category, x.CreatedBy, x.CreatedOn, x.ModifiedBy, x.ModifiedOn);

    private sealed record ImportValidationIssue(string Field, string? InvalidValue, string Message);

    private sealed record CustomerImportRow(
        int ExcelRow,
        string Company,
        string Contact,
        string Phone1,
        string Email,
        string CountryCode,
        string Country,
        string Phone2,
        string Phone3,
        string State,
        string City,
        string Category);
}

public sealed class CustomerConflictException(string message) : Exception(message);
public sealed class CustomerValidationException(string message) : Exception(message);
public sealed class CustomerImportFileException(string message, Exception innerException) : Exception(message, innerException);
