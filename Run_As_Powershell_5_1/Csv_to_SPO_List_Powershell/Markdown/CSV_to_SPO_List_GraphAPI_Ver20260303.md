# PowerShell 5.1 Architecture – CSV to SharePoint Online List via Microsoft Graph

> Runtime: **Windows PowerShell 5.1**  
> Authentication Mode: **App-Only (Client Credentials Flow)**  
> API: **Microsoft Graph v1.0**

---

## 1) Functionality and Execution Flow

This PowerShell script performs a **CSV-to-SharePoint Online List data migration** using Microsoft Graph API with application permissions.

### 1.1 Overall Purpose

The script:

- Reads configuration from `config.json`
- Authenticates to Microsoft Graph using Client ID + Client Secret
- Validates token permissions
- Locates the target SharePoint Site and List
- Compares CSV headers with SharePoint columns
- Automatically creates missing columns (Multiple Lines of Text)
- Migrates CSV data into the target list using Graph `$batch`
- Logs all actions and errors

---

### 1.2 Execution Flow

#### Step 1 – Initialization and Configuration

- Validate existence of `config.json`
- Read:
  - Tenant ID
  - Client ID
  - Client Secret
  - Site URL
  - List Name
  - CSV file path
  - Log folder path

If `config.json` does not exist → script stops immediately.

---

#### Step 2 – Logging Setup

- Creates log directory if not exists
- Generates log file:
- All execution steps are logged with timestamps

---

#### Step 3 – Authentication to Microsoft Graph

Uses OAuth 2.0 Client Credentials Flow:

- Token Endpoint:

---

#### Step 4 – Token Permission Validation

Function: `Test-MyTokenPermission`

- Decodes JWT token payload
- Displays:
  - Delegated permissions (`scp`) if present
  - Application permissions (`roles`)
  - Token expiration time

This ensures:

- Correct permission type
- Token validity

---

#### Step 5 – Retrieve SharePoint Site ID

- Extracts Host + Path from Site URL

---

#### Step 6 – Validate Target List

If:

- List not found → script stops immediately
- List found → proceed

---

#### Step 7 – CSV Analysis

- Import CSV
- Extract headers
- Compare against:
- Existing SharePoint columns
- Reserved system fields

---

#### Step 8 – Column Auto-Creation

For each CSV header:

- Skip system reserved fields
- Convert name:
- Replace `Author` → `FileCreatedBy`
- Remove special characters
- Prefix with:
  ```
  postgreSQL_
  ```

If column does not exist:

Create via Graph:

```json
{
  "name": "postgreSQL_FieldName",
  "displayName": "OriginalHeader",
  "text": {
    "allowMultipleLines": true
  }
}
```
