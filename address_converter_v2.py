"""
Address Formatter - Google Maps Integration
==========================================

This script uses Google Maps to format addresses from an Excel spreadsheet into
standardized components (street, city, state, postal code, country) for easier parsing.

Features:
- Reads addresses from a specified Excel file starting from row 3 (skips headers)
- Uses Selenium WebDriver to search addresses on Google Maps
- Extracts address components from Google Maps dropdown suggestions
- Displays formatted results for analysis and verification
- Includes error handling and logging for failed address lookups

The script uses Google Maps as a formatting tool rather than for search verification,
making it easier to parse address components consistently.

Requirements:
- pandas
- openpyxl
- selenium
- Microsoft Edge WebDriver

Author: Automation Script
Date: August 2025
Version: 2.1
"""

import pandas as pd
import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
import time
import logging
from pathlib import Path
from typing import Tuple, List, Optional
from datetime import datetime
import shutil

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('address_converter.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# Configuration Constants
INPUT_FILE = r"C:\Users\AD53949\OneDrive - Lumen\Documents\A\Automation Projects\COG Bulk Request\RFP 669 - Submittal Form C.xlsx"
OUTPUT_FILE_TEMPLATE = r"C:\Users\AD53949\OneDrive - Lumen\Documents\A\Automation Projects\COG Bulk Request\2025_UTEN_Bulk-Qualification-Form_E-W  - Completed.xlsx"
INPUT_SHEET_INDEX = 1  # Second tab (0-indexed)
ADDRESS_COLUMN_INDEX = 2  # Third column (0-indexed) - Column C
COMPLEX_FLAG_COLUMN_INDEX = 9  # Column J (0-indexed) - determines output sheet
INPUT_START_ROW = 3  # Start reading addresses from row 3 (1-indexed)
WEBDRIVER_TIMEOUT = 10  # Seconds to wait for web elements
SEARCH_DELAY = 2  # Seconds to wait after searching on Google Maps

# Output sheet names (based on Excel tab order)
# Sheet 2: Non Complex Bulk Intake - for addresses with EMPTY column J
# Sheet 3: Complex & Diversity Bulk Intake - for addresses with X in column J
NON_COMPLEX_SHEET = "Non Complex Bulk Intake"  # Sheet 2 - for empty column J  
COMPLEX_SHEET = "Complex & Diversity Bulk Intake"  # Sheet 3 - for X in column J


class AddressConverter:
    """Main class for processing addresses using Google Maps."""
    
    def __init__(self):
        """Initialize the AddressConverter with configuration."""
        self.driver: Optional[webdriver.Edge] = None
        self.input_file = Path(INPUT_FILE)
        
        # Create a timestamped output file name
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        template_path = Path(OUTPUT_FILE_TEMPLATE)
        self.output_file = template_path.parent / f"{template_path.stem}_Results_{timestamp}{template_path.suffix}"
        
        # Copy the template file to create our working copy
        if Path(OUTPUT_FILE_TEMPLATE).exists():
            shutil.copy2(OUTPUT_FILE_TEMPLATE, self.output_file)
            logger.info(f"Created working copy: {self.output_file}")
        else:
            logger.error(f"Template file not found: {OUTPUT_FILE_TEMPLATE}")
        
    def setup_webdriver(self) -> webdriver.Edge:
        """
        Set up and configure the Edge WebDriver.
        
        Returns:
            webdriver.Edge: Configured Edge WebDriver instance
            
        Raises:
            Exception: If WebDriver setup fails
        """
        try:
            # Configure Edge options
            options = Options()
            options.add_argument("--disable-notifications")
            options.add_argument("--disable-popup-blocking")
            options.add_argument("--start-maximized")
            # Remove headless mode for debugging - uncomment below line for headless operation
            # options.add_argument("--headless")
            
            # Specify the path to your WebDriver executable
            driver_path = r"C:\Users\AD53949\OneDrive - Lumen\Documents\A\Automation Projects\COG Bulk Request\msedgedriver.exe"
            service = Service(driver_path)
            
            # Initialize WebDriver with explicit service
            driver = webdriver.Edge(service=service, options=options)
            driver.implicitly_wait(WEBDRIVER_TIMEOUT)
            
            logger.info("WebDriver initialized successfully")
            return driver
            
        except Exception as e:
            logger.error(f"Failed to initialize WebDriver: {e}")
            raise
    
    def extract_address_components(self, driver: webdriver.Edge, address: str) -> Tuple[str, str, str, str, str, bool]:
        """
        Search for an address on Google Maps and extract components by clicking the first dropdown result.
        
        Args:
            driver (webdriver.Edge): The WebDriver instance
            address (str): The address to search for
            
        Returns:
            Tuple[str, str, str, str, str, bool]: 
                (street, city, state, postal_code, country, has_error)
        """
        try:
            # Navigate to Google Maps
            driver.get("https://www.google.com/maps")
            
            # Wait for and find the search box
            wait = WebDriverWait(driver, WEBDRIVER_TIMEOUT)
            search_box = wait.until(EC.presence_of_element_located((By.ID, "searchboxinput")))
            
            # Clear and enter the address
            search_box.clear()
            search_box.send_keys(address)
            
            # Wait for dropdown to appear
            time.sleep(3)
            
            # Find and click the first dropdown item
            try:
                # Look for the first dropdown item with the OyjIsf class or DgCNMb container
                first_dropdown_item = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "div.DgCNMb[role='gridcell']")))
                first_dropdown_item.click()
                
                # Wait for the page to load the selected address
                time.sleep(3)
                
                # Now extract the address from the search result page
                # Look for the address element that appears after clicking
                address_element = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "span.DkEaL")))
                full_address = address_element.text.strip()
                
                # Parse the full address into components
                street, city, state, postal = self._parse_address_text(full_address)
                
            except (TimeoutException, NoSuchElementException):
                # Fallback: try pressing Enter to select first result
                search_box.send_keys(Keys.RETURN)
                time.sleep(3)
                
                # Try to find address in the result
                try:
                    address_element = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "span.DkEaL")))
                    full_address = address_element.text.strip()
                    street, city, state, postal = self._parse_address_text(full_address)
                except:
                    # If all else fails, return the original address
                    street, city, state, postal = self._parse_address_text(address)
            
            country = "US"  # Default to US
            
            logger.info(f"Extracted: Street='{street}', City='{city}', State='{state}', Postal='{postal}'")
            return street, city, state, postal, country, False
            
        except (TimeoutException, NoSuchElementException) as e:
            logger.warning(f"Could not extract address for '{address}': {e}")
            return address, "", "", "", "", True
        except Exception as e:
            logger.error(f"Unexpected error processing '{address}': {e}")
            return address, "", "", "", "", True
    
    def _parse_address_text(self, text: str) -> Tuple[str, str, str, str]:
        """
        Parse address text into components.
        
        Args:
            text (str): Full address text
            
        Returns:
            Tuple[str, str, str, str]: (street, city, state, postal)
        """
        try:
            # Clean the text
            text = text.strip()
            
            # Google Maps typically formats as: "Street Address, City, State ZIP"
            # Split by comma first
            parts = [part.strip() for part in text.split(',')]
            
            if len(parts) >= 3:
                # Standard format: Street, City, State ZIP
                street = parts[0]
                city = parts[1]
                # Last part should contain state and postal
                state_postal_part = parts[-1].strip()
                state_postal = state_postal_part.split()
                state = state_postal[0] if state_postal else ""
                postal = state_postal[1] if len(state_postal) > 1 else ""
                return street, city, state, postal
                
            elif len(parts) == 2:
                # Format: Street, City State ZIP
                street = parts[0]
                city_state_postal = parts[1].strip().split()
                
                # Find state (2 uppercase letters) and postal (5+ digits)
                state = ""
                postal = ""
                city_words = []
                
                for i, word in enumerate(city_state_postal):
                    if len(word) == 2 and word.isupper() and word.isalpha():
                        # Found state
                        state = word
                        city_words = city_state_postal[:i]
                        # Next word might be postal code
                        if i + 1 < len(city_state_postal):
                            next_word = city_state_postal[i + 1]
                            if next_word.isdigit() and len(next_word) >= 5:
                                postal = next_word
                        break
                
                city = " ".join(city_words)
                return street, city, state, postal
                
            else:
                # Single part - try to parse space-separated
                words = text.split()
                if len(words) >= 4:
                    # Look for state and postal at the end
                    postal = ""
                    state = ""
                    
                    # Check if last word is a zip code
                    if words[-1].isdigit() and len(words[-1]) >= 5:
                        postal = words[-1]
                        words = words[:-1]
                    
                    # Check if next-to-last word is a state
                    if len(words) >= 2 and len(words[-1]) == 2 and words[-1].isupper():
                        state = words[-1]
                        words = words[:-1]
                    
                    # Split remaining into street and city
                    if len(words) >= 3:
                        # Assume first part with numbers is street, rest is city
                        street_parts = []
                        city_parts = []
                        found_number = False
                        
                        for word in words:
                            if any(char.isdigit() for char in word) or not found_number:
                                street_parts.append(word)
                                if any(char.isdigit() for char in word):
                                    found_number = True
                            else:
                                city_parts.append(word)
                        
                        street = " ".join(street_parts) if street_parts else words[0]
                        city = " ".join(city_parts) if city_parts else " ".join(words[1:])
                    else:
                        street = " ".join(words)
                        city = ""
                    
                    return street, city, state, postal
                else:
                    # Too few words, return as street
                    return text, "", "", ""
                    
        except Exception as e:
            logger.warning(f"Error parsing address '{text}': {e}")
            return text, "", "", ""
    
    def read_input_addresses(self) -> List[Tuple[str, bool]]:
        """
        Read addresses and complex flags from the input Excel file.
        
        Returns:
            List[Tuple[str, bool]]: List of tuples (address, is_complex) to process
            
        Raises:
            FileNotFoundError: If input file doesn't exist
            Exception: If there's an error reading the file
        """
        try:
            if not self.input_file.exists():
                raise FileNotFoundError(f"Input file not found: {self.input_file}")
            
            # Read the Excel file starting from row 2 (header=1 means row 2 is headers, data starts from row 3)
            df = pd.read_excel(
                self.input_file, 
                sheet_name=INPUT_SHEET_INDEX, 
                engine='openpyxl',
                header=1  # Row 2 contains headers (0-indexed), so data starts from row 3
            )
            
            # Extract addresses and complex flags from the specified columns
            address_data = []
            
            for i in range(len(df)):
                # Get address from column C (index 2)
                address = df.iloc[i, ADDRESS_COLUMN_INDEX]
                
                # Skip if address is empty or invalid
                if pd.isna(address):
                    continue
                    
                addr_str = str(address).strip()
                
                # Only skip if address is clearly invalid (very minimal filtering)
                if not addr_str or len(addr_str) < 5:
                    continue
                
                # Get complex flag from column J (index 9)
                complex_flag = df.iloc[i, COMPLEX_FLAG_COLUMN_INDEX] if len(df.columns) > COMPLEX_FLAG_COLUMN_INDEX else None
                
                # Determine if this is a complex request (column J has "X")
                is_complex = str(complex_flag).strip().upper() == 'X' if not pd.isna(complex_flag) else False
                
                address_data.append((addr_str, is_complex))
            
            logger.info(f"Read {len(address_data)} valid addresses from input file")
            logger.info(f"Complex requests: {sum(1 for _, is_complex in address_data if is_complex)}")
            logger.info(f"Non-complex requests: {sum(1 for _, is_complex in address_data if not is_complex)}")
            
            return address_data
            
        except Exception as e:
            logger.error(f"Error reading input file: {e}")
            raise
    
    def write_output_data(self, processed_data: List[Tuple[str, str, str, str, str, bool]]) -> None:
        """
        Write processed address data to the appropriate Excel sheets based on complexity flag.
        
        Logic:
        - is_complex = False (EMPTY column J) → Sheet 2: "Non Complex Bulk Intake" 
        - is_complex = True (X in column J) → Sheet 3: "Complex & Diversity Bulk Intake"
        
        Args:
            processed_data (List[Tuple]): List of tuples containing 
                (street, city, state, postal, country, is_complex) for each address
        """
        try:
            # Group data by complexity
            non_complex_data = []  # For "Non Complex Bulk Intake" sheet
            complex_data = []      # For "Complex & Diversity Bulk Intake" sheet
            
            for street, city, state, postal, country, is_complex in processed_data:
                data_row = [street, city, state, postal, country]
                if is_complex:  # X in column J
                    complex_data.append(data_row)
                else:  # Empty column J
                    non_complex_data.append(data_row)
            
            logger.info(f"Non-complex addresses (empty column J): {len(non_complex_data)} -> '{NON_COMPLEX_SHEET}' sheet")
            logger.info(f"Complex addresses (X in column J): {len(complex_data)} -> '{COMPLEX_SHEET}' sheet")
            
            # Load the output workbook
            if self.output_file.exists():
                workbook = openpyxl.load_workbook(self.output_file)
            else:
                logger.error(f"Output file not found: {self.output_file}")
                return
            
            # Write non-complex data to first sheet (starts at row 8)
            if non_complex_data and NON_COMPLEX_SHEET in workbook.sheetnames:
                ws = workbook[NON_COMPLEX_SHEET]
                self._clear_and_write_to_sheet(ws, non_complex_data, start_row=8)
                logger.info(f"[OK] Wrote {len(non_complex_data)} non-complex addresses to '{NON_COMPLEX_SHEET}' sheet starting at row 8")
            
            # Write complex data to second sheet (starts at row 9)
            if complex_data and COMPLEX_SHEET in workbook.sheetnames:
                ws = workbook[COMPLEX_SHEET]
                self._clear_and_write_to_sheet(ws, complex_data, start_row=9)
                logger.info(f"[OK] Wrote {len(complex_data)} complex addresses to '{COMPLEX_SHEET}' sheet starting at row 9")
            
            # Save the workbook with retry logic
            max_retries = 3
            for attempt in range(max_retries):
                try:
                    workbook.save(self.output_file)
                    logger.info(f"[OK] Results written to {self.output_file}")
                    break
                except PermissionError as e:
                    if attempt < max_retries - 1:
                        logger.warning(f"File access denied (attempt {attempt + 1}/{max_retries}). The file might be open in Excel. Retrying in 5 seconds...")
                        time.sleep(5)
                    else:
                        logger.error(f"Failed to save after {max_retries} attempts. Please close the Excel file and try again.")
                        raise
                except Exception as e:
                    logger.error(f"Unexpected error saving file: {e}")
                    raise
            
        except Exception as e:
            logger.error(f"Error writing output data: {e}")
            raise
    
    def _clear_and_write_to_sheet(self, worksheet, data: List[List[str]], start_row: int = 8) -> None:
        """
        Clear existing data and write new data to a specific worksheet starting from specified row.
        
        Args:
            worksheet: The openpyxl worksheet object
            data: List of rows to write, each row is [street, city, state, postal, country]
            start_row: Row number to start writing data (default 8)
        """
        try:
            # Clear existing data from start_row onwards
            max_row = worksheet.max_row
            if max_row >= start_row:
                for row in range(start_row, max_row + 1):
                    for col in range(2, 7):  # Columns B through F
                        worksheet.cell(row=row, column=col, value=None)
            
            # Write new data
            self._write_to_sheet(worksheet, data, start_row)
            
        except Exception as e:
            logger.error(f"Error clearing and writing to sheet {worksheet.title}: {e}")
            raise
    
    def _write_to_sheet(self, worksheet, data: List[List[str]], start_row: int = 8) -> None:
        """
        Write data to a specific worksheet starting from specified row.
        
        Args:
            worksheet: The openpyxl worksheet object
            data: List of rows to write, each row is [street, city, state, postal, country]
            start_row: Row number to start writing data (default 8)
        """
        try:
            # Column mapping: B=Address, C=City, D=State, E=Postal, F=Country
            col_mapping = {
                'address': 2,    # Column B
                'city': 3,       # Column C
                'state': 4,      # Column D
                'postal': 5,     # Column E
                'country': 6     # Column F
            }
            
            for i, row_data in enumerate(data):
                row_num = start_row + i
                street, city, state, postal, country = row_data
                
                # Write to the appropriate columns
                worksheet.cell(row=row_num, column=col_mapping['address'], value=street)
                worksheet.cell(row=row_num, column=col_mapping['city'], value=city)
                worksheet.cell(row=row_num, column=col_mapping['state'], value=state)
                worksheet.cell(row=row_num, column=col_mapping['postal'], value=postal)
                worksheet.cell(row=row_num, column=col_mapping['country'], value=country)
            
            logger.info(f"Wrote {len(data)} rows to {worksheet.title} sheet starting at row {start_row}")
            
        except Exception as e:
            logger.error(f"Error writing to sheet {worksheet.title}: {e}")
            raise
    
    def process_addresses(self) -> None:
        """
        Main method to process addresses and write components to appropriate Excel sheets.
        """
        try:
            logger.info("Starting address formatting using Google Maps...")
            
            # Read input addresses with complexity flags
            address_data = self.read_input_addresses()
            if not address_data:
                logger.warning("No addresses found to process")
                return
            
            # For full processing, process all addresses
            logger.info(f"Processing all {len(address_data)} addresses...")
            
            # Setup WebDriver
            self.driver = self.setup_webdriver()
            
            # Process each address
            processed_data = []
            save_interval = 10  # Save every 10 addresses
            
            for i, (address, is_complex) in enumerate(address_data, 1):
                logger.info(f"Processing address {i}/{len(address_data)}: {address} {'(Complex)' if is_complex else '(Non-Complex)'}")
                
                street, city, state, postal, country, has_error = self.extract_address_components(
                    self.driver, address
                )
                
                processed_data.append((street, city, state, postal, country, is_complex))
                
                if has_error:
                    logger.warning(f"Failed to process: {address}")
                
                # Save progress every 10 addresses
                if i % save_interval == 0:
                    logger.info(f"Saving progress at address {i}...")
                    self.write_output_data(processed_data)
                    logger.info(f"Progress saved! Processed {i}/{len(address_data)} addresses so far.")
                
                # Small delay between addresses to be nice to Google
                time.sleep(1)
            
            # Write final results to appropriate Excel sheets
            if processed_data:
                logger.info("Saving final results...")
                self.write_output_data(processed_data)
            
            logger.info("Address formatting and Excel writing completed successfully")
            
        except Exception as e:
            logger.error(f"Error during address processing: {e}")
            raise
        finally:
            # Clean up WebDriver
            if self.driver:
                self.driver.quit()
                logger.info("WebDriver closed")


def main():
    """
    Main function to run the address converter.
    """
    try:
        converter = AddressConverter()
        converter.process_addresses()
        print("Address conversion and Excel writing completed successfully!")
        
    except Exception as e:
        logger.error(f"Application failed: {e}")
        print(f"Error: {e}")
        return 1
    
    return 0


if __name__ == "__main__":
    exit(main())
