import time
import pandas as pd
import os
import re
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager

def main():
    # Setup Driver
    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    wait = WebDriverWait(driver, 20)
    
    all_data = []

    try:
        # Open URL
        url = "https://igrsup.gov.in/igrsup/newPropertySearchAction#"
        driver.get(url)
        print("Opened website")
        time.sleep(3)

        # Select District
        district_xpath = '//*[@id="districtCode"]/option[23]'
        wait.until(EC.element_to_be_clickable((By.XPATH, district_xpath))).click()
        print("Selected District")
        time.sleep(3)

        # Select Tehsil/SRO
        tehsil_xpath = '//*[@id="sroCode"]/option[2]'
        wait.until(EC.element_to_be_clickable((By.XPATH, tehsil_xpath))).click()
        print("Selected Tehsil")
        time.sleep(3)

        # Select Village
        village_xpath = '//*[@id="villageCode3"]/option[2]'
        wait.until(EC.element_to_be_clickable((By.XPATH, village_xpath))).click()
        print("Selected Village")
        time.sleep(3)

        # Test with just one item first (User requested 1 property only -> Now 2 properties)
        for i in range(1, 3):
            try:
                print(f"\n{'='*50}")
                print(f"Processing item {i}")
                
                # Input Khasara/House/Plot No
                input_box = wait.until(EC.presence_of_element_located((By.XPATH, '//*[@id="propNEWAddress"]')))
                input_box.clear()
                input_box.send_keys(str(i))
                
                # Click Submit
                submit_btn = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="commonBtn"]')))
                submit_btn.click()
                time.sleep(3)
                
                # Check if there are results
                try:
                    # Wait for result table to appear
                    result_table_xpath = '//*[@id="div2"]/table'
                    result_table = wait.until(EC.presence_of_element_located((By.XPATH, result_table_xpath)))
                    
                    # Find all rows in the results table (skipping header if any, usually tbody rows)
                    # Assuming the table structure is standard, we look for rows with a clickable link
                    # We re-find rows in every iteration to avoid stale elements
                    rows = driver.find_elements(By.XPATH, '//*[@id="div2"]/table/tbody/tr')
                    num_rows = len(rows)
                    print(f"Found {num_rows} result rows for search {i}")

                    for row_idx in range(num_rows):
                        print(f"--- Processing Row {row_idx + 1}/{num_rows} for Search {i} ---")
                        try:
                            # Re-find the row to avoid StaleElementReferenceException
                            rows = driver.find_elements(By.XPATH, '//*[@id="div2"]/table/tbody/tr')
                            if row_idx >= len(rows):
                                break
                            
                            row = rows[row_idx]
                            
                            # Click on the result cell (usually the first cell or explicit link)
                            # The user mentioned "View Full Details" (पूर्ण विवरण देखें)
                            result_cell = row.find_element(By.XPATH, './td') # Clicking the cell usually works
                            result_cell.click()
                            print("Clicked result row...")
                            
                            # Handle Tab Switch to Details Page (Tab 2)
                            main_window = driver.current_window_handle
                            wait.until(EC.number_of_windows_to_be(2))
                            
                            windows = driver.window_handles
                            details_window = [w for w in windows if w != main_window][0]
                            driver.switch_to.window(details_window)
                            print("Switched to Details Tab")
                            
                            # Wait for page to load
                            time.sleep(3)
                            
                            # Extract Table data 
                            print("Extracting details data...")
                            table_data = extract_table_by_column_index(driver)
                            
                            if not table_data:
                                print("Primary extraction failed, trying alternative...")
                                table_data = extract_table_alternative(driver)
                            
                            if table_data:
                                print(f"Extracted {len(table_data)} records from details page")
                                for rec_idx, current_data in enumerate(table_data):
                                    # Construct Filename Components if data exists (for reference, though download disabled)
                                    # reg_no = current_data.get('Registration_No', 'UnknownReg')
                                    # reg_year = current_data.get('Registration_Year', 'UnknownYear')
                                    
                                    # Download Logic Removed
                                    
                                    # Add metadata
                                    current_data['Search_Input_ID'] = i
                                    current_data['Result_Row_Index'] = row_idx + 1
                                    
                                    # Append to main list
                                    df = pd.DataFrame([current_data])
                                    all_data.append(df)
                            else:
                                print("No data extracted from details page.")
                            
                            # Close Details Tab and Switch back
                            driver.close()
                            driver.switch_to.window(main_window)
                            time.sleep(1) # Brief pause before next row

                        except Exception as e:
                            print(f"Error processing row {row_idx + 1}: {e}")
                            # Ensure we are back on the main window if things fail
                            if len(driver.window_handles) > 1:
                                for w in driver.window_handles:
                                    if w != main_window:
                                        driver.switch_to.window(w)
                                        driver.close()
                                driver.switch_to.window(main_window)
                                
                    # Incremental Save
                    if all_data:
                        print(f"Saving incremental data...")
                        final_df = pd.concat(all_data, ignore_index=True)
                        output_file = 'igr_data_final.xlsx'
                        final_df.to_excel(output_file, index=False)
                        print(f"Incremental save: {len(final_df)} records to {output_file}")
                    
                except Exception as e:
                    print(f"No results found for item {i} or error: {e}")
                
            except Exception as e:
                print(f"Error processing item {i}: {e}")
                import traceback
                traceback.print_exc()
                time.sleep(3)

        # Final Save (Backup)
        if all_data:
            print(f"Finalizing data collection...")
            final_df = pd.concat(all_data, ignore_index=True)
            output_file = 'igr_data_final.xlsx'
            final_df.to_excel(output_file, index=False)
            print(f"Data saved to {output_file}")
            print(f"Total records collected: {len(final_df)}")
            
            # Print sample
            print("\nFirst 3 rows:")
            print(final_df.head(3).to_string())
        else:
            print("No data collected.")

    except Exception as e:
        print(f"Global Error: {e}")
        import traceback
        traceback.print_exc()

    finally:
        print("\n" + "="*50)
        print("Finalizing...")
        try:
            driver.quit()
        except:
            pass

def extract_table_by_column_index(driver):
    """Extract table data by dynamically finding headers and mapping columns"""
    table_data = []
    
    try:
        # Get the main table
        # Using a more specific xpath if possible, or just the ID
        table = driver.find_element(By.ID, 'tablepaging')
        
        # 1. Extract Headers
        headers = []
        try:
            # Try to find header row (usually the first row or th elements)
            # We look for the first tr that contains th or td with bold/header styling
            header_rows = table.find_elements(By.XPATH, './tbody/tr')
            if not header_rows:
                 header_rows = table.find_elements(By.TAG_NAME, 'tr')

            if header_rows:
                # Check first few rows for headers
                for i in range(min(3, len(header_rows))):
                    row = header_rows[i]
                    header_cells = row.find_elements(By.XPATH, './th')
                    if not header_cells:
                         header_cells = row.find_elements(By.XPATH, './td')
                    
                    # Heuristic: If we found enough cells, assume this is header
                    if len(header_cells) > 3:
                         for cell in header_cells:
                            header_text = cell.text.strip()
                            if header_text:
                                headers.append(header_text)
                            else:
                                headers.append(f"Column_{len(headers)}")
                         break
                        
                print(f"Found {len(headers)} raw headers: {headers}")
                headers = normalize_headers(headers)
                print(f"Normalized headers: {headers}")

        except Exception as e:
            print(f"Error extracting headers: {e}")
            headers = [
                'Serial_No', 'Registration_Year', 'Registration_No', 
                'Party_Name', 'Party_Address', 'Property_Details', 
                'Khasara_No', 'Registration_Date', 'Document_Type', 'View_Details'
            ]
            print(f"Using fallback headers: {headers}")

        # 2. Extract Data Rows
        # Crucial: Only get direct children of tbody to avoid nested tables
        # 2. Extract Data Rows
        # Crucial: Only get direct children of tbody to avoid nested tables
        # Optimization: Use XPath to filter rows that have at least 2 columns to avoid iterating 1000+ empty rows
        rows = table.find_elements(By.XPATH, './tbody/tr[count(td) >= 2]')
        if not rows:
             rows = table.find_elements(By.TAG_NAME, 'tr')
             # Apply manual filter if fallback used
             if len(rows) > 100:
                 rows = [r for r in rows if len(r.find_elements(By.TAG_NAME, 'td')) >= 2]
        
        print(f"Found {len(rows)} potential rows")
        
        valid_rows_count = 0
        for row_idx, row in enumerate(rows):
            try:
                # Limit to 10 rows (User request for faster testing)
                if valid_rows_count >= 10:
                    print("Reached limit of 10 rows. Stopping extraction.")
                    break
                    
                # Skip header row (checking for Hindi keywords explicitly)
                cells = row.find_elements(By.XPATH, './td | ./th')
                if not cells: 
                    continue
                    
                cell_texts = [c.text.strip() for c in cells]
                header_keywords = ['पंजी. वर्ष', 'पक्षकार का नाम', 'सम्पत्ति का विवरण', 'क्र.सं.', 'Registration Year', 'Party Name']
                
                # If any cell contains a header keyword, skip this row
                if any(keyword in text for text in cell_texts for keyword in header_keywords):
                     # print(f"Skipping header row {row_idx}")
                     continue

                # Get all td elements in this row (Direct children ONLY)
                cells = row.find_elements(By.XPATH, './td')
                
                # Check column count match
                # If cells are significantly fewer than headers, it's likely a spacer or garbage row
                if len(cells) < len(headers) - 2:
                    # print(f"Skipping row {row_idx}: Found {len(cells)} cells, expected ~{len(headers)}")
                    continue

                row_data = {}
                
                # Map cells to headers
                for i, cell in enumerate(cells):
                    if i < len(headers):
                        col_name = headers[i]
                        # Use special extraction for potential nested content
                        if any(x in col_name for x in ['Party', 'Name', 'Address', 'Details', 'नाम', 'सम्पत्ति', 'Khasara']):
                             row_data[col_name] = extract_nested_text(cell)
                        else:
                             row_data[col_name] = clean_text(cell)
                    else:
                        # Extra cells without headers
                        row_data[f"Extra_Col_{i}"] = clean_text(cell)
                
                # Determine if we have useful data (at least 2 fields populated)
                populated = sum(1 for v in row_data.values() if v and isinstance(v, str) and len(v.strip()) > 0)
                if populated < 2:
                     continue

                # Document Download Logic (Limited to first 10 rows as per request)
                # Check for "Select" / "चयन करे" link in this row
                # usually it's in a cell with text 'चयन करे' or an anchor tag
                doc_present = 'No'
                doc_name = 'NA'
                
                try:
                    # Look for the specific link in this row
                    # User specified xpath: //a[text()='चयन करे'] (relative to row)
                    select_link = row.find_elements(By.XPATH, ".//a[contains(text(), 'चयन')]")
                    
                    if select_link and valid_rows_count < 10:
                        print(f"  Downloading document for row {valid_rows_count + 1}...")
                        select_link[0].click()
                        
                        # Use data for filename
                        reg_no = row_data.get('Registration_No', 'Unknown')
                        reg_year = row_data.get('Registration_Year', 'Year')
                        
                        saved_filename = download_document_tab(driver, reg_no, reg_year, valid_rows_count + 1)
                        if saved_filename:
                            doc_present = 'Yes'
                            doc_name = saved_filename
                        else:
                            doc_name = 'Download Failed'
                    elif select_link:
                         doc_present = 'Yes'
                         doc_name = 'Skipped (Limit Reached)'
                    
                except Exception as e:
                    print(f"  Error handling download for row: {e}")
                
                row_data['Document_Present'] = doc_present
                row_data['Document_Name'] = doc_name

                table_data.append(row_data)
                valid_rows_count += 1
                
            except Exception as e:
                print(f"  Error in row {row_idx}: {e}")
                continue
        
        print(f"Extracted {valid_rows_count} valid data rows")

    except Exception as e:
        print(f"Error in extraction: {e}")
    
    return table_data

def download_document_tab(driver, reg_no, reg_year, unique_id):
    """
    Handles Tab 3 interactions: Switch, Save, Close.
    Returns the filename.
    """
    try:
        # Wait for tab open
        WebDriverWait(driver, 10).until(EC.number_of_windows_to_be(3))
        
        # Switch to new tab (index 2 usually, identifying it is safer)
        current_handle = driver.current_window_handle
        all_handles = driver.window_handles
        new_handle = [h for h in all_handles if h != current_handle and h != all_handles[0]][-1]
        
        driver.switch_to.window(new_handle)
        
        # Wait for content
        time.sleep(5) # Allow render
        
        # Filename
        safe_reg = str(reg_no).replace('/', '-').strip()
        filename = f"{safe_reg}_{reg_year}_{unique_id}.html"
        
        # Save to 'document' folder
        save_dir = os.path.join(os.getcwd(), 'document')
        if not os.path.exists(save_dir):
            os.makedirs(save_dir)
            print(f"    Created directory: {save_dir}")
            
        file_path = os.path.join(save_dir, filename)
        
        # Save
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(driver.page_source)
            
        print(f"    Saved: {file_path}")
        
        # Close and Return
        driver.close()
        driver.switch_to.window(current_handle)
        
        return filename
        
    except Exception as e:
        print(f"    Download Error: {e}")
        # Attempt recovery
        if len(driver.window_handles) > 2:
             driver.close()
             # Try switching back
             driver.switch_to.window(driver.window_handles[1]) 
        return None

def extract_table_alternative(driver):
    """Alternative extraction method using text parsing"""
    table_data = []
    
    try:
        # Get the entire table text
        table = driver.find_element(By.ID, 'tablepaging')
        table_text = table.text
        
        # Split into lines
        lines = table_text.split('\n')
        
        # Find data sections
        current_row = {}
        for line in lines:
            line = line.strip()
            if not line:
                continue
                
            # Check if line starts a new record (has serial number pattern)
            if re.match(r'^\d+$', line) and len(line) < 5:
                # Save previous row if exists
                if current_row:
                    table_data.append(current_row)
                    current_row = {}
                current_row['Serial_No'] = line
            elif 'JAN' in line or 'FEB' in line or 'MAR' in line or 'APR' in line:
                # This might be a date
                current_row['Registration_Date'] = line
            elif 'विक्रय' in line or 'दान' in line or 'पट्टा' in line:
                # This might be document type
                current_row['Document_Type'] = line
            elif re.match(r'^\d{4}$', line):
                # Might be registration year
                current_row['Registration_Year'] = line
            elif re.match(r'^\d{3,5}$', line):
                # Might be registration number
                current_row['Registration_No'] = line
        
        # Add last row
        if current_row:
            table_data.append(current_row)
            
    except Exception as e:
        print(f"Error in alternative extraction: {e}")
    
    return table_data

def clean_text(cell):
    """Clean text from a cell"""
    try:
        return cell.text.strip()
    except:
        return ""


def normalize_headers(raw_headers):
    """Maps Hindi/Raw headers to Standard English keys"""
    header_map = {
        'पंजी. वर्ष': 'Registration_Year',
        'पंजी. सं.': 'Registration_No',
        'क्र.सं.': 'Serial_No',
        'पक्षकार का नाम': 'Party_Name',
        'पक्षकार का पता': 'Party_Address',
        'सम्पत्ति का विवरण': 'Property_Details',
        'खसरा': 'Khasara_No',
        'पंजीकरण तिथि': 'Registration_Date',
        'लेखपत्र का विवरण': 'Document_Type', # Corrected mapping based on logs
        'लेख पत्र': 'Document_Type',
        'पूर्ण विवरण': 'View_Details',
        'चयन': 'Select',
        'Registration Year': 'Registration_Year',
        'Registration No': 'Registration_No'
    }
    
    normalized = []
    for h in raw_headers:
        matched = False
        h_clean = h.strip()
        for key, value in header_map.items():
            if key in h_clean:
                normalized.append(value)
                matched = True
                break
        if not matched:
            normalized.append(h_clean if h_clean else f"Col_{len(normalized)}")
            
    return normalized

def extract_nested_text(cell):
    """Extract text from cell, handling nested tables"""
    try:
        # Check for nested tables
        tables = cell.find_elements(By.TAG_NAME, 'table')
        if tables:
            texts = []
            for table in tables:
                text = table.text.strip()
                if text:
                    texts.append(text)
            return '\n'.join(texts)
        
        # Check for spans
        spans = cell.find_elements(By.TAG_NAME, 'span')
        if spans:
            texts = []
            for span in spans:
                text = span.text.strip()
                if text:
                    texts.append(text)
            return '\n'.join(texts) if texts else cell.text.strip()
        
        return cell.text.strip()
    except:
        return cell.text.strip()

if __name__ == "__main__":
    main()
