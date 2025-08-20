# Address Converter Documentation

## Overview

The Address Converter is a Python application that processes addresses from an Excel spreadsheet using Google Maps to extract standardized address components. It's designed to be efficient, robust, and well-documented.

## Features

### Core Functionality
- **Smart Address Reading**: Reads addresses from Excel starting from row 3, automatically skipping headers
- **Header Detection**: Intelligently filters out header rows and invalid addresses (like "Z-Location")
- **Google Maps Integration**: Uses Selenium WebDriver to search addresses on Google Maps
- **Component Extraction**: Extracts standardized address components (street, city, state, postal code, country)
- **Error Handling**: Comprehensive error handling with detailed logging
- **Flexible Output**: Writes processed data to Excel starting from row 7

### Technical Improvements
- **Class-based Architecture**: Object-oriented design for better maintainability
- **Type Hints**: Full type annotations for better code clarity
- **Logging System**: Comprehensive logging to both file and console
- **Configuration Constants**: Centralized configuration for easy modification
- **Exception Handling**: Robust error handling at every level
- **Resource Management**: Proper cleanup of WebDriver resources

## Installation

### Prerequisites
```bash
pip install pandas openpyxl selenium
```

### WebDriver Setup
- Download Microsoft Edge WebDriver from the official Microsoft website
- Ensure the WebDriver is in your system PATH or update the script with the correct path

## Configuration

### File Paths
Update these constants in the script for your environment:
```python
INPUT_FILE = r"path\to\your\input\file.xlsx"
OUTPUT_FILE = r"path\to\your\output\file.xlsx"
```

### Processing Parameters
```python
INPUT_SHEET_INDEX = 1      # Which sheet to read from (0-indexed)
ADDRESS_COLUMN_INDEX = 2   # Which column contains addresses (0-indexed)
INPUT_START_ROW = 3        # Start reading from row 3 (1-indexed)
OUTPUT_START_ROW = 7       # Start writing to row 7 (1-indexed)
```

### Timing Parameters
```python
WEBDRIVER_TIMEOUT = 10     # Seconds to wait for web elements
SEARCH_DELAY = 3          # Seconds to wait after searching
```

## Usage

### Basic Usage
```python
from address_converter_v2 import AddressConverter

converter = AddressConverter()
converter.process_addresses()
```

### Command Line Usage
```bash
python address_converter_v2.py
```

## Input File Format

The script expects an Excel file with:
- **Sheet**: Second tab (index 1)
- **Address Column**: Column C (index 2)
- **Data Start**: Row 3 (headers in rows 1-2)

### Example Input Structure
```
Row 1: [Headers]
Row 2: [Sub-headers like "Z-Location"]
Row 3: 106 S 43rd Ave, Caldwell 83605
Row 4: 1118 F ST, LEWISTON ID 83501
Row 5: 11321 W CHINDEN BLVD GARDEN CITY ID 83714
...
```

## Output File Format

The script writes to:
- **Start Row**: Row 7
- **Columns**: A (Street), B (City), C (State), D (Postal), E (Country)

### Example Output Structure
```
Row 7: 106 S 43rd Ave | Caldwell | ID | 83605 | US
Row 8: 1118 F ST | LEWISTON | ID | 83501 | US
Row 9: 11321 W CHINDEN BLVD | GARDEN CITY | ID | 83714 | US
...
```

## Logging

The application creates detailed logs in `address_converter.log` with:
- **INFO**: Normal processing information
- **WARNING**: Non-fatal issues (e.g., addresses that couldn't be processed)
- **ERROR**: Fatal errors that stop processing

### Log Examples
```
2025-08-19 10:30:15,123 - INFO - Read 150 valid addresses from input file
2025-08-19 10:30:20,456 - INFO - Processing address 1/150: 106 S 43rd Ave, Caldwell 83605
2025-08-19 10:30:25,789 - INFO - Successfully processed: 106 S 43rd Ave, Caldwell 83605 -> 106 S 43rd Ave, Caldwell, ID 83605
```

## Error Handling

### Common Issues and Solutions

#### FileNotFoundError
**Issue**: Input file not found
**Solution**: Verify the file path in `INPUT_FILE` constant

#### WebDriver Issues
**Issue**: WebDriver fails to initialize
**Solution**: 
- Ensure Edge WebDriver is installed
- Check that Edge browser is up to date
- Verify WebDriver is in system PATH

#### Address Processing Failures
**Issue**: Some addresses can't be processed
**Solution**: 
- Check the log file for specific error messages
- Verify addresses are properly formatted
- Some addresses may not be found on Google Maps

## Performance Considerations

### Processing Speed
- **Average**: ~3-5 seconds per address
- **Factors**: Network speed, Google Maps response time
- **Batch Size**: No built-in batching, processes sequentially

### Memory Usage
- **Low**: Processes one address at a time
- **Cleanup**: Properly closes WebDriver resources

### Network Requirements
- **Internet Connection**: Required for Google Maps access
- **Bandwidth**: Minimal, just web page loading

## Customization

### Adding New Output Columns
1. Update `OUTPUT_COLUMNS` dictionary
2. Modify `write_output_data` method
3. Update `extract_address_components` return tuple

### Changing Address Parsing Logic
Modify the `_parse_google_maps_address` method to handle different address formats.

### Adding New Input Sources
Extend the `read_input_addresses` method to support other file formats.

## Security Considerations

- **Web Scraping**: Uses Google Maps within their terms of service
- **Rate Limiting**: Built-in delays prevent overwhelming Google's servers
- **Data Privacy**: Processes addresses locally, no external data transmission except to Google Maps

## Troubleshooting

### Common Problems

1. **"No addresses found to process"**
   - Check that INPUT_START_ROW is correct
   - Verify addresses are in the correct column
   - Check for proper address formatting

2. **"WebDriver initialization failed"**
   - Install/update Microsoft Edge
   - Download matching Edge WebDriver
   - Check system PATH

3. **"Could not extract address"**
   - Address may not exist on Google Maps
   - Check internet connection
   - Review address formatting

### Debug Mode
For debugging, you can:
1. Remove `--headless` option to see browser actions
2. Increase `SEARCH_DELAY` for slower processing
3. Check the log file for detailed error information

## Version History

### Version 2.0 (Current)
- Complete rewrite with object-oriented design
- Added comprehensive logging
- Improved error handling
- Added header detection and filtering
- Better documentation and type hints

### Version 1.0 (Previous)
- Basic functionality with procedural code
- Limited error handling
- Manual row counting

## Support

For issues or questions:
1. Check the log file for detailed error messages
2. Verify configuration settings
3. Test with a small subset of addresses first
4. Review this documentation for common solutions
