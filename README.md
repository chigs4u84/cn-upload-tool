# CN Upload Generator

Windows desktop tool: turns a scheme working Excel file (sheets `WORKING` + `SALE`) into two upload files:

- `CN_Header_*.xlsx` - one credit-note header per party
- `CN_Lines_*.xlsx` - CN amount split across products in proportion to scheme sale
- `CN_Log_*.xlsx` - check list

## Use
1. Download `CNUploadTool.exe` from **Releases** (no install needed).
2. First run: fill Settings or click **Import settings...** with your settings file.
3. Browse to the input file, click **GENERATE UPLOAD FILES**.

The app checks Releases on startup and offers to update itself.
