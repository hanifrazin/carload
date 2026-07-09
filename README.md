# Carload Postman Audit Trail

A Node.js CLI tool that executes Postman collections, captures resolved requests/responses, and generates comprehensive audit trail reports in JSON and Excel formats.

## Features

- ✅ **Postman Collection Execution** - Runs collections using Newman
- ✅ **Variable Resolution Capture** - Intercepts resolved headers and payload (no `{{variable}}` masks)
- ✅ **Automatic Directory Structure** - Creates organized folders by date (Indonesian format)
- ✅ **JSON File Generation** - Saves header, payload, and response as pretty-printed JSON
- ✅ **Excel Report Generation** - Creates formatted Excel files with all request data
- ✅ **Request Mapping** - Maps console output to request execution accurately
- ✅ **Error Handling** - Robust error handling for missing files and execution failures

## Prerequisites

### System Requirements
- **Node.js** ≥ 14.0.0
- **npm** (Node Package Manager)
- **Postman Collection** (JSON format)

### Installation

1. **Install Node.js**
   - Download from [nodejs.org](https://nodejs.org/)
   - Verify installation:
     ```bash
     node --version
     npm --version
     ```

2. **Clone/Download the Project**
   ```bash
   # Navigate to your project directory
   cd /path/to/your/project
   
   # Or extract the downloaded zip file
   ```

3. **Install Dependencies**
   ```bash
   cd carload
   npm install
   ```
   
   This will install:
   - `newman` - Postman collection runner
   - `exceljs` - Excel file generation
   - `postman-collection` - Collection manipulation

## Usage

### Basic Usage
```bash
node index.js <collection.json> [environment.json]
```

### Examples

**1. Run with collection only:**
```bash
node index.js my-collection.json
```

**2. Run with collection and environment:**
```bash
node index.js my-collection.json my-environment.json
```

**3. Get help:**
```bash
node index.js --help
```

### Command Line Arguments

| Argument | Required | Description |
|----------|----------|-------------|
| `collection.json` | Yes | Path to Postman collection JSON file |
| `environment.json` | No | Path to Postman environment JSON file |
| `--help` or `-h` | No | Display help information |

## Output Structure

After execution, the tool creates the following directory structure:

```
Rabu, 09-07-2026/                   # Root folder (Indonesian date format)
├── Get User Details/               # Request subfolder
│   ├── header_Get_User_Details.json
│   ├── payload_Get_User_Details.json
│   └── response_Get_User_Details.json
├── Create Order/                    # Another request subfolder
│   ├── header_Create_Order.json
│   ├── payload_Create_Order.json
│   └── response_Create_Order.json
└── result_my-collection.xlsx       # Excel report
```

### File Details

**JSON Files:**
- `header_[name].json` - Resolved request headers (no variable masks)
- `payload_[name].json` - Resolved request body/payload (no variable masks)
- `response_[name].json` - Response body from server

**Excel Report:**
Contains all requests with columns:
- No | Request Name | Base Url | API Endpoint | Method | Header | Payload | Response Code | Response
- Bold headers with auto-filter
- Text-wrapped JSON cells
- Pretty-printed JSON with apostrophe prefix to prevent Excel parsing errors

## How It Works

### 1. Collection Preparation
The tool injects a test script into each request in the collection:
```javascript
console.log("___RESOLVED_DATA___", JSON.stringify({
    name: pm.info.requestName,
    headers: pm.request.headers.toObject(),
    body: pm.request.body ? pm.request.body.raw : "",
    url: pm.request.url.toString()
}));
```

### 2. Newman Execution
- Runs the modified collection
- Captures console output via Newman's `console` event
- Parses resolved data (headers, payload, URL)
- Maps data to each request execution

### 3. Data Processing
- Creates directory structure based on Indonesian date format
- Sanitizes folder and sheet names
- Handles duplicate names with numbering
- Formats JSON for proper Excel display

### 4. Report Generation
- Creates JSON files for each request
- Generates Excel report with all data
- Applies styling and formatting

## Configuration

### Package.json Dependencies

The project uses these specific versions:
```json
{
  "dependencies": {
    "exceljs": "^4.4.0",
    "newman": "^6.2.1",
    "postman-collection": "^4.2.0"
  }
}
```

### Collection Requirements

Your Postman collection should:
- Be exported as **Collection v2.1** JSON
- Include proper request names
- Can include Pre-request scripts (for tokens, signatures, etc.)
- Can use environment variables

## Troubleshooting

### Common Issues

**1. "File not found" error**
- Ensure the collection path is correct
- Check file permissions
- Verify JSON file format

**2. Excel parsing errors**
- The tool already handles this by prefixing JSON with apostrophe
- If issues persist, check Excel version compatibility

**3. Duplicate folder names**
- The tool automatically appends numbers for duplicates
- Maximum folder name length: 100 characters

**4. Newman execution errors**
- Verify Postman collection format
- Check environment variables
- Ensure all required pre-request scripts work

### Debug Mode

To see detailed output:
```bash
# Add console logging in index.js
console.log('Debug:', data);
```

## Performance Considerations

- **Large Collections**: The tool processes requests sequentially
- **Memory Usage**: Response bodies are stored in memory during execution
- **File Size**: Excel files can grow large with many requests or large responses
- **Timeout**: Default timeout is 30 seconds per request

## Best Practices

1. **Test Collections First**: Run your collection in Postman before using this tool
2. **Use Environments**: Pass environment files for variable management
3. **Check Output**: Verify generated files after execution
4. **Clean Old Reports**: Remove old audit directories periodically
5. **Version Control**: Consider adding `.gitignore` for audit folders

## Development

### Project Structure
```
carload/
├── index.js          # Main CLI script
├── package.json      # Dependencies and metadata
├── README.md         # This file
└── node_modules/     # Dependencies (generated)
```

### Extending the Tool

To add new features:
1. Modify the `PostmanAuditTrail` class in `index.js`
2. Add new methods for additional functionality
3. Update CLI arguments parsing if needed
4. Test with sample collections

## Support

For issues or questions:
1. Check the troubleshooting section
2. Verify Node.js and npm versions
3. Ensure all dependencies are installed
4. Test with a simple Postman collection

## License

MIT License - See included license file for details.

---

**Note**: This tool is designed for audit and compliance purposes. Ensure you have proper authorization to run collections and store request/response data.