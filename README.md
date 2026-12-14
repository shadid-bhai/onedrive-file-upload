# OneDrive File Uploader

A Python script that uploads local files to OneDrive via the **Microsoft Graph API** and **MSAL** (`msal.PublicClientApplication`) interactive sign-in. It checks whether the destination file already exists, uses a direct `PUT` request for files up to 4 MB, and switches to a chunked upload session (`createUploadSession`) with progress output for larger files.

---

## Features

- **Interactive MSAL Authentication:** Acquires a delegated access token via `PublicClientApplication` for `Files.ReadWrite`.
- **Path Existence Check:** Queries the target OneDrive item path first so existing files are not overwritten unintentionally.
- **Automatic Upload Strategy:**
  - **Files up to 4 MB:** Uploads in a single `PUT` request to `:/content`.
  - **Files over 4 MB:** Creates a Graph upload session (`:/createUploadSession`) and streams chunks (320 KiB multiples) with percentage progress updates.
- **URL-Safe Path Encoding:** Escapes folder and file names for OneDrive drive paths and prints the resulting `webUrl` when available.

---

## Project Structure

```text
.
├── main.py                 # Main upload script (replace with your actual .py filename)
├── requirements.txt        # Python dependencies
├── .gitignore              # Ignored files and directories
└── README.md               # Project documentation
```

---

## Prerequisites

1. **Python 3.9+** installed.
2. **Microsoft Entra ID (Azure) App Registration:**
   - Register an application in the Microsoft Entra admin center.
   - Enable **Public client/native flows** (or configure a redirect URI supported by interactive MSAL flows, such as `http://localhost`).
   - Add delegated Microsoft Graph permission: `Files.ReadWrite`.

---

## Installation

Clone the repository and install the required packages:

```bash
git clone <your-repository-url>
cd <your-repository-directory>
pip install -r requirements.txt
```

---

## Configuration

Update the configuration variables at the top of the script before running it:

| Variable | Description | Example |
| :--- | :--- | :--- |
| `CLIENT_ID` | Application (client) ID from Microsoft Entra ID | `"11111111-2222-3333-4444-555555555555"` |
| `AUTHORITY` | Entra authority URL for your account type | `"https://login.microsoftonline.com/consumers"` |
| `LOCAL_FILE_PATH` | Path to the local file to upload | `"./notes/lecture_01.pdf"` |
| `ONEDRIVE_FOLDER` | Target folder path in OneDrive (use `""` for root) | `"Study/EECE"` |
| `SCOPES` | Microsoft Graph permission scopes | `["Files.ReadWrite"]` |

> **Note:** On personal Microsoft accounts, `"https://login.microsoftonline.com/consumers"` is typically used; for work/school or specific tenants, use your tenant ID (`https://login.microsoftonline.com/<tenant-id>`) or `"common"`.

---

## Usage

Run the script from your terminal:

```bash
python main.py
```

1. Your browser opens for Microsoft sign-in and consent on the first run.
2. The script checks whether the file already exists at the target OneDrive path.
3. For files larger than 4 MB, it prints chunk upload progress (`File uploaded: XX.X%`) and outputs the file's `webUrl` once complete.
