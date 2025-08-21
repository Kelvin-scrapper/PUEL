import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import requests
import os
from datetime import datetime
from bs4 import BeautifulSoup
import re
import time

class TreasuryDebtDownloader:
    def __init__(self, download_dir="downloads"):
        """
        Initialize the downloader
        
        Args:
            download_dir (str): Directory to save downloaded files
        """
        self.base_url = "https://www.gov.pl/web/finance/Historical-data"
        self.download_dir = download_dir
        self.driver = None
        self.session = requests.Session()
        
        # Create download directory if it doesn't exist
        if not os.path.exists(self.download_dir):
            os.makedirs(self.download_dir)
    
    def setup_chrome_driver(self):
        """
        Setup undetected Chrome driver with download preferences
        """
        try:
            # Chrome options for undetected chrome
            options = uc.ChromeOptions()
            
            # Set download preferences
            prefs = {
                "download.default_directory": os.path.abspath(self.download_dir),
                "download.prompt_for_download": False,
                "download.directory_upgrade": True,
                "safebrowsing.enabled": True
            }
            options.add_experimental_option("prefs", prefs)
            
            # Additional options to avoid detection
            options.add_argument("--no-sandbox")
            options.add_argument("--disable-dev-shm-usage")
            options.add_argument("--disable-gpu")
            options.add_argument("--window-size=1920,1080")
            
            # Headless mode (enabled for production use)
            options.add_argument("--headless")
            
            print("Setting up undetected Chrome driver...")
            self.driver = uc.Chrome(options=options)
            
            # Set page load timeout
            self.driver.set_page_load_timeout(30)
            
            print("Chrome driver setup complete")
            return True
            
        except Exception as e:
            print(f"Error setting up Chrome driver: {e}")
            return False
    
    def close_driver(self):
        """
        Close the Chrome driver
        """
        if self.driver:
            try:
                self.driver.quit()
                print("Chrome driver closed")
            except:
                pass
    
    def get_state_treasury_debt_link_selenium(self):
        """
        Universal method to find State Treasury Debt download link using comprehensive search strategies
        
        Returns:
            str: Direct download URL for the State Treasury Debt file
        """
        try:
            if not self.setup_chrome_driver():
                return None
            
            print(f"Navigating to: {self.base_url}")
            self.driver.get(self.base_url)
            
            # Wait for page to load
            WebDriverWait(self.driver, 15).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            
            # Wait additional time for dynamic content
            time.sleep(3)
            
            print("Page loaded, performing universal search for State Treasury Debt...")
            
            # UNIVERSAL SEARCH PATTERNS - covering all possible variations
            search_patterns = [
                # English variations
                "state treasury debt", "state_treasury_debt", "treasury debt", "treasury_debt",
                "state debt", "government debt", "public debt", "sovereign debt",
                # Polish variations  
                "dług skarbu państwa", "dlug skarbu panstwa", "zadłużenie skarbu",
                "dług państwa", "dlug panstwa", "zadluzenie skarbu",
                # File pattern variations
                "state treasury", "treasury", "debt", "skarbu", "dlug"
            ]
            
            # ENHANCED COMPREHENSIVE ELEMENT SEARCH STRATEGIES
            search_strategies = [
                # Strategy 1: Target .file-download class (most specific for this site)
                lambda: self._search_by_file_download_class(),
                # Strategy 2: Search attachment URLs
                lambda: self._search_by_attachment_urls(),
                # Strategy 3: Exact text matching
                lambda: self._search_by_exact_text_match(),
                # Strategy 4: Span extension pattern
                lambda: self._search_by_span_extension_pattern(),
                # Strategy 5: Enhanced href patterns
                lambda: self._search_by_href_patterns(),
                # Strategy 6: Text content matching
                lambda: self._search_by_text_content(search_patterns),
                # Strategy 7: Download attributes
                lambda: self._search_by_download_attributes(),
                # Strategy 8: File extension matching
                lambda: self._search_by_file_extensions(),
                # Strategy 9: CSS classes and IDs
                lambda: self._search_by_css_classes(),
                # Strategy 10: Deep content analysis
                lambda: self._search_by_deep_content_analysis(search_patterns),
                # Strategy 11: Alt text and titles
                lambda: self._search_by_alt_and_title_attributes(search_patterns)
            ]
            
            # Execute each strategy until one succeeds
            for i, strategy in enumerate(search_strategies, 1):
                try:
                    print(f"Executing search strategy {i}...")
                    result = strategy()
                    if result:
                        print(f"SUCCESS: Found download link using strategy {i}: {result}")
                        return result
                except Exception as e:
                    print(f"Strategy {i} failed: {e}")
                    continue
            
            # Final fallback: Manual inspection and user guidance
            print("All automated strategies failed. Performing manual page inspection...")
            return self._manual_inspection_fallback()
            
        except Exception as e:
            print(f"Error in universal search: {e}")
            return None
        finally:
            self.close_driver()
    
    def _search_by_href_patterns(self):
        """Search by href URL patterns with enhanced specificity"""
        href_patterns = [
            "state_treasury_debt", "treasury_debt", "state_debt", "treasury",
            "debt", "skarbu", "dlug", ".xlsx", ".xls", "attachment"
        ]
        
        all_links = self.driver.find_elements(By.TAG_NAME, "a")
        scored_links = []
        
        for link in all_links:
            href = link.get_attribute('href') or ""
            text = link.text.lower()
            aria_label = link.get_attribute('aria-label') or ""
            
            score = 0
            # Score based on href content
            for pattern in href_patterns:
                if pattern.lower() in href.lower():
                    if pattern in ["state_treasury_debt", "treasury_debt"]:
                        score += 10  # Exact match gets highest score
                    elif pattern in ["treasury", "debt"]:
                        score += 5
                    else:
                        score += 2
            
            # Score based on visible text
            if "state treasury debt" in text:
                score += 15
            elif "treasury debt" in text:
                score += 10
            elif "treasury" in text and "debt" in text:
                score += 8
            
            # Score based on aria-label
            if "state_treasury_debt" in aria_label.lower():
                score += 12
            elif "treasury" in aria_label.lower() and "debt" in aria_label.lower():
                score += 8
            
            if score > 0:
                scored_links.append((href, score, text, aria_label))
        
        # Return the highest scored link
        if scored_links:
            scored_links.sort(key=lambda x: x[1], reverse=True)
            return scored_links[0][0]
        return None
    
    def _search_by_file_download_class(self):
        """Specifically target .file-download class elements"""
        try:
            file_download_elements = self.driver.find_elements(By.CSS_SELECTOR, ".file-download")
            
            for element in file_download_elements:
                # Get all attributes and text
                href = element.get_attribute('href') or ""
                text = element.text.lower()
                aria_label = element.get_attribute('aria-label') or ""
                
                # Combine all searchable content
                all_content = f"{href} {text} {aria_label}".lower()
                
                # Check for State Treasury Debt patterns
                treasury_patterns = [
                    "state treasury debt", "state_treasury_debt", 
                    "treasury debt", "treasury_debt"
                ]
                
                for pattern in treasury_patterns:
                    if pattern in all_content:
                        print(f"Found State Treasury Debt via .file-download class: {href}")
                        return href
                
                # Also check for xlsx files with treasury/debt context
                if ".xlsx" in all_content and ("treasury" in all_content or "debt" in all_content):
                    print(f"Found potential treasury debt file: {href}")
                    return href
            
        except Exception as e:
            print(f"Error searching .file-download elements: {e}")
        
        return None
    
    def _search_by_attachment_urls(self):
        """Search for /attachment/ URLs which are common for government file downloads"""
        try:
            all_links = self.driver.find_elements(By.TAG_NAME, "a")
            attachment_links = []
            
            for link in all_links:
                href = link.get_attribute('href') or ""
                
                if "/attachment/" in href:
                    text = link.text.lower()
                    aria_label = link.get_attribute('aria-label') or ""
                    
                    # Score attachment links
                    score = 1  # Base score for being an attachment
                    
                    # Higher scores for treasury/debt content
                    if "state treasury debt" in f"{text} {aria_label}".lower():
                        score += 10
                    elif "treasury" in f"{text} {aria_label}".lower():
                        score += 5
                    elif "debt" in f"{text} {aria_label}".lower():
                        score += 3
                    elif ".xlsx" in href.lower():
                        score += 2
                    
                    attachment_links.append((href, score, text))
            
            # Return the highest scored attachment
            if attachment_links:
                attachment_links.sort(key=lambda x: x[1], reverse=True)
                return attachment_links[0][0]
                
        except Exception as e:
            print(f"Error searching attachment URLs: {e}")
        
        return None
    
    def _search_by_exact_text_match(self):
        """Search for exact text matches"""
        try:
            # Look for elements containing exact text "State Treasury Debt"
            xpath_expressions = [
                "//a[contains(text(), 'State Treasury Debt')]",
                "//a[contains(., 'State Treasury Debt')]",
                "//a//*[contains(text(), 'State Treasury Debt')]/ancestor::a",
                "//a[@aria-label[contains(., 'State_Treasury_Debt')]]",
                "//a[@aria-label[contains(., 'State Treasury Debt')]]"
            ]
            
            for xpath in xpath_expressions:
                try:
                    elements = self.driver.find_elements(By.XPATH, xpath)
                    for element in elements:
                        href = element.get_attribute('href')
                        if href:
                            print(f"Found exact text match: {href}")
                            return href
                except:
                    continue
                    
        except Exception as e:
            print(f"Error in exact text search: {e}")
        
        return None
    
    def _search_by_span_extension_pattern(self):
        """Search for the specific span.extension pattern in the HTML"""
        try:
            # Look for span elements with class "extension" containing treasury debt patterns
            extension_spans = self.driver.find_elements(By.CSS_SELECTOR, "span.extension")
            
            for span in extension_spans:
                text = span.text.lower()
                if "state" in text and "treasury" in text and "debt" in text:
                    # Find the parent link
                    try:
                        parent_link = span.find_element(By.XPATH, "./ancestor::a[1]")
                        href = parent_link.get_attribute('href')
                        if href:
                            print(f"Found via span.extension pattern: {href}")
                            return href
                    except:
                        continue
                        
        except Exception as e:
            print(f"Error searching span.extension elements: {e}")
        
        return None
    
    def _search_by_text_content(self, patterns):
        """Search by visible text content"""
        all_elements = self.driver.find_elements(By.XPATH, "//*[text()]")
        
        for element in all_elements:
            try:
                text = element.text.lower().strip()
                if text:
                    for pattern in patterns:
                        if pattern.lower() in text:
                            # Check if this element or parent is a link
                            if element.tag_name == "a":
                                return element.get_attribute('href')
                            
                            # Check parent elements for links
                            parent = element
                            for _ in range(3):  # Check up to 3 levels up
                                try:
                                    parent = parent.find_element(By.XPATH, "..")
                                    if parent.tag_name == "a":
                                        return parent.get_attribute('href')
                                except:
                                    break
                            
                            # Check for nearby links
                            nearby_links = element.find_elements(By.XPATH, ".//a | ../a | ../../a")
                            if nearby_links:
                                return nearby_links[0].get_attribute('href')
            except:
                continue
        return None
    
    def _search_by_download_attributes(self):
        """Search elements with download attributes"""
        download_elements = self.driver.find_elements(By.XPATH, "//*[@download or contains(@class, 'download') or contains(@id, 'download')]")
        
        for element in download_elements:
            href = element.get_attribute('href')
            download_attr = element.get_attribute('download')
            text = element.text.lower()
            
            # Check if it's related to treasury/debt
            if any(keyword in (href or "").lower() + (download_attr or "").lower() + text 
                   for keyword in ["treasury", "debt", "skarbu", "dlug", "state"]):
                return href or element.get_attribute('src')
        return None
    
    def _search_by_file_extensions(self):
        """Search for Excel file links"""
        file_patterns = [".xlsx", ".xls", ".xlsm"]
        all_links = self.driver.find_elements(By.TAG_NAME, "a")
        
        potential_files = []
        for link in all_links:
            href = link.get_attribute('href') or ""
            text = link.text.lower()
            
            for pattern in file_patterns:
                if pattern in href.lower():
                    # Score based on relevance to treasury/debt
                    score = 0
                    relevance_keywords = ["treasury", "debt", "state", "skarbu", "dlug"]
                    for keyword in relevance_keywords:
                        if keyword in href.lower() + text:
                            score += 1
                    
                    potential_files.append((href, score, text))
        
        # Return the most relevant file
        if potential_files:
            potential_files.sort(key=lambda x: x[1], reverse=True)
            return potential_files[0][0]
        return None
    
    def _search_by_css_classes(self):
        """Search by CSS classes and IDs"""
        css_patterns = [
            ".file-download", ".download-link", ".document", ".report",
            "#treasury", "#debt", "#download", "[class*='treasury']",
            "[class*='debt']", "[id*='treasury']", "[id*='debt']"
        ]
        
        for pattern in css_patterns:
            try:
                elements = self.driver.find_elements(By.CSS_SELECTOR, pattern)
                for element in elements:
                    if element.tag_name == "a":
                        return element.get_attribute('href')
                    # Look for links within the element
                    links = element.find_elements(By.TAG_NAME, "a")
                    if links:
                        return links[0].get_attribute('href')
            except:
                continue
        return None
    
    def _search_by_deep_content_analysis(self, patterns):
        """Deep analysis of page content"""
        # Get all text content from the page
        page_text = self.driver.execute_script("return document.body.innerText").lower()
        
        # Find the most relevant section
        max_matches = 0
        best_section = None
        
        # Split page into sections and analyze
        paragraphs = self.driver.find_elements(By.XPATH, "//p | //div | //section | //article")
        
        for paragraph in paragraphs:
            try:
                text = paragraph.text.lower()
                matches = sum(1 for pattern in patterns if pattern.lower() in text)
                
                if matches > max_matches:
                    max_matches = matches
                    best_section = paragraph
            except:
                continue
        
        # Search for links in the best matching section
        if best_section and max_matches > 0:
            links = best_section.find_elements(By.XPATH, ".//a | ../a | ../../a")
            for link in links:
                href = link.get_attribute('href')
                if href and any(ext in href.lower() for ext in ['.xlsx', '.xls', 'download']):
                    return href
        
        return None
    
    def _search_by_alt_and_title_attributes(self, patterns):
        """Search by alt text and title attributes"""
        elements_with_attributes = self.driver.find_elements(By.XPATH, "//*[@alt or @title]")
        
        for element in elements_with_attributes:
            alt_text = (element.get_attribute('alt') or "").lower()
            title_text = (element.get_attribute('title') or "").lower()
            
            for pattern in patterns:
                if pattern.lower() in alt_text or pattern.lower() in title_text:
                    # If it's a link, return it
                    if element.tag_name == "a":
                        return element.get_attribute('href')
                    
                    # Look for parent or nearby links
                    try:
                        parent_link = element.find_element(By.XPATH, "./ancestor::a[1]")
                        return parent_link.get_attribute('href')
                    except:
                        pass
        return None
    
    def _manual_inspection_fallback(self):
        """Last resort: detailed page analysis and logging"""
        print("\n" + "="*60)
        print("MANUAL INSPECTION MODE")
        print("="*60)
        
        # Log all download-related elements found
        all_links = self.driver.find_elements(By.TAG_NAME, "a")
        download_candidates = []
        
        for i, link in enumerate(all_links):
            href = link.get_attribute('href') or ""
            text = link.text.strip()
            
            # Score potential candidates
            score = 0
            if any(ext in href.lower() for ext in ['.xlsx', '.xls']):
                score += 3
            if any(word in href.lower() for word in ['treasury', 'debt', 'skarbu', 'dlug']):
                score += 2
            if any(word in text.lower() for word in ['treasury', 'debt', 'skarbu', 'dlug']):
                score += 1
            if 'download' in href.lower() or 'download' in text.lower():
                score += 1
            
            if score > 0:
                download_candidates.append({
                    'href': href,
                    'text': text,
                    'score': score,
                    'index': i
                })
        
        # Sort by relevance score
        download_candidates.sort(key=lambda x: x['score'], reverse=True)
        
        print(f"Found {len(download_candidates)} potential download candidates:")
        for i, candidate in enumerate(download_candidates[:10]):  # Show top 10
            print(f"{i+1}. Score: {candidate['score']} | Text: '{candidate['text'][:50]}...' | URL: {candidate['href'][:80]}...")
        
        # Return the best candidate if available
        if download_candidates:
            best_candidate = download_candidates[0]
            print(f"\nSelecting best candidate with score {best_candidate['score']}")
            return best_candidate['href']
        
        print("No suitable download candidates found.")
        return None
    
    def get_state_treasury_debt_link(self):
        """
        UNIVERSAL method to find State Treasury Debt download link
        Uses comprehensive search strategies that adapt to any website structure
        
        Returns:
            str: Direct download URL for the State Treasury Debt file
        """
        # Primary method: Use advanced Selenium with universal search
        print("Starting UNIVERSAL search for State Treasury Debt file...")
        download_url = self.get_state_treasury_debt_link_selenium()
        
        if download_url:
            return download_url
        
        # Fallback method: Enhanced requests-based search
        print("Selenium search complete. Trying enhanced requests method...")
        try:
            print(f"Accessing: {self.base_url}")
            
            # Use multiple user agents to avoid blocking
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
            }
            
            response = self.session.get(self.base_url, headers=headers)
            response.raise_for_status()
            
            soup = BeautifulSoup(response.content, 'html.parser')
            
            # ENHANCED UNIVERSAL SEARCH PATTERNS - Based on actual HTML structure
            universal_patterns = [
                # Exact filename patterns from the HTML
                r"state.*treasury.*debt", r"state_treasury_debt", r"treasury.*debt", r"treasury_debt",
                # Specific patterns for the .file-download structure
                r"file-download.*state.*treasury", r"file-download.*treasury.*debt",
                # Attachment URL patterns
                r"attachment.*state", r"attachment.*treasury", r"attachment.*debt",
                # Polish patterns
                r"dług.*skarbu.*państwa", r"dlug.*skarbu.*panstwa", r"zadłużenie.*skarbu",
                # Aria-label patterns
                r"download.*file.*state.*treasury", r"aria-label.*state.*treasury",
                # File extension patterns with context
                r"state.*treasury.*\.xlsx", r"treasury.*debt.*\.xlsx",
                # Zero-width space patterns (from the HTML)
                r"state.*treasury.*debt.*xlsx", r"treasury.*debt.*xlsx"
            ]
            
            # Search in all possible elements with enhanced scoring
            all_elements = soup.find_all(['a', 'link', 'button', 'div', 'span'], href=True)
            all_elements.extend(soup.find_all(class_=re.compile(r"file-download|download|file|document|report", re.I)))
            all_elements.extend(soup.find_all(id=re.compile(r"download|file|document|report", re.I)))
            
            # Also specifically search for the file-download class
            file_download_elements = soup.find_all(class_="file-download")
            all_elements.extend(file_download_elements)
            
            scored_candidates = []
            
            for element in all_elements:
                href = element.get('href', '') or element.get('src', '')
                text = element.get_text(strip=True) if hasattr(element, 'get_text') else str(element)
                class_attr = ' '.join(element.get('class', []))
                id_attr = element.get('id', '')
                aria_label = element.get('aria-label', '')
                
                # Combine all searchable text
                searchable_content = f"{href} {text} {class_attr} {id_attr} {aria_label}".lower()
                
                # Enhanced scoring system
                score = 0
                matched_patterns = []
                
                # Exact match bonuses
                if "state treasury debt" in searchable_content:
                    score += 20
                elif "state_treasury_debt" in searchable_content:
                    score += 18
                elif "treasury debt" in searchable_content:
                    score += 15
                
                # Pattern matching with weighted scores
                for pattern in universal_patterns:
                    if re.search(pattern, searchable_content, re.IGNORECASE):
                        if 'state.*treasury.*debt' in pattern:
                            score += 15  # Highest relevance
                        elif 'treasury.*debt' in pattern:
                            score += 12
                        elif 'attachment' in pattern:
                            score += 8  # Government attachment URLs are highly relevant
                        elif 'file-download' in pattern:
                            score += 10  # The specific class from the HTML
                        elif 'xlsx' in pattern:
                            score += 5  # File type match
                        else:
                            score += 3
                        matched_patterns.append(pattern)
                
                # Class-specific bonuses
                if 'file-download' in class_attr:
                    score += 12  # This is the exact class from the HTML
                if '/attachment/' in href:
                    score += 8   # Government attachment pattern
                if 'download' in searchable_content:
                    score += 3
                if any(ext in href.lower() for ext in ['.xlsx', '.xls']):
                    score += 5
                
                # Penalty for irrelevant content
                if 'public debt' in searchable_content and 'state treasury' not in searchable_content:
                    score -= 5  # Lower priority for other debt files
                
                if score > 0:
                    scored_candidates.append({
                        'href': href,
                        'text': text[:100],
                        'score': score,
                        'patterns': matched_patterns,
                        'class': class_attr,
                        'aria_label': aria_label[:50]
                    })
            
            # Sort by score and return the best match
            scored_candidates.sort(key=lambda x: x['score'], reverse=True)
            
            print(f"Found {len(scored_candidates)} potential candidates")
            for i, candidate in enumerate(scored_candidates[:5]):  # Show top 5
                print(f"  {i+1}. Score: {candidate['score']:2d} | Class: {candidate['class'][:20]} | Text: {candidate['text'][:40]}... | URL: {candidate['href'][:50]}...")
            
            if scored_candidates:
                best_match = scored_candidates[0]
                href = best_match['href']
                
                # Convert relative URL to absolute if needed
                if href.startswith('/'):
                    download_url = f"https://www.gov.pl{href}"
                elif href.startswith('http'):
                    download_url = href
                else:
                    # Try to construct full URL
                    download_url = f"https://www.gov.pl/{href.lstrip('./')}"
                
                print(f"BEST MATCH: {download_url}")
                print(f"   Score: {best_match['score']} | Class: {best_match['class']} | Aria: {best_match['aria_label']}")
                return download_url
            
            raise Exception("No suitable download candidates found in requests method")
            
        except Exception as e:
            print(f"Enhanced requests method failed: {e}")
            
            # Final fallback: Try common direct URLs
            print("Trying common direct URL patterns...")
            common_urls = [
                "https://www.gov.pl/attachment/state_treasury_debt.xlsx",
                "https://www.gov.pl/web/finance/state_treasury_debt.xlsx", 
                "https://www.gov.pl/documents/state_treasury_debt.xlsx",
                "https://www.gov.pl/files/state_treasury_debt.xlsx"
            ]
            
            for url in common_urls:
                try:
                    test_response = self.session.head(url)
                    if test_response.status_code == 200:
                        print(f"Success: Found working direct URL: {url}")
                        return url
                except:
                    continue
            
            print("Error: All universal search methods exhausted")
            return None
    
    def download_with_selenium(self, url):
        """
        Download file using Selenium (for cases where direct download doesn't work)
        Maintains original filename when possible
        
        Args:
            url (str): Download URL
            
        Returns:
            str: Path to downloaded file
        """
        try:
            if not self.setup_chrome_driver():
                return None
            
            print(f"Downloading with Selenium: {url}")
            
            # Navigate to the download URL
            self.driver.get(url)
            
            # Wait a bit for download to start
            time.sleep(5)
            
            # Check if file was downloaded
            downloaded_files = []
            for file in os.listdir(self.download_dir):
                if file.endswith(('.xlsx', '.xls')):
                    file_path = os.path.join(self.download_dir, file)
                    # Only consider recently downloaded files (last 30 seconds)
                    if time.time() - os.path.getmtime(file_path) < 30:
                        downloaded_files.append((file_path, os.path.getmtime(file_path)))
            
            if downloaded_files:
                # Get the most recently modified file
                latest_file = max(downloaded_files, key=lambda x: x[1])[0]
                
                # Clean the filename and maintain original structure
                original_name = os.path.basename(latest_file)
                cleaned_name = self._clean_filename(original_name)
                
                # If the cleaned name is different, rename the file
                if cleaned_name != original_name:
                    new_path = os.path.join(self.download_dir, cleaned_name)
                    
                    # Only add timestamp if file already exists
                    if os.path.exists(new_path):
                        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                        name, ext = os.path.splitext(cleaned_name)
                        cleaned_name = f"{name}_{timestamp}{ext}"
                        new_path = os.path.join(self.download_dir, cleaned_name)
                    
                    os.rename(latest_file, new_path)
                    print(f"File downloaded and cleaned: {new_path}")
                    return new_path
                else:
                    print(f"File downloaded: {latest_file}")
                    return latest_file
            
            # If automatic download didn't work, try clicking download button
            try:
                download_button = WebDriverWait(self.driver, 10).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, "a[download], .download-btn, .file-download"))
                )
                download_button.click()
                print("Clicked download button, waiting for download...")
                
                # Wait for download
                time.sleep(10)
                
                # Check for downloaded files again
                downloaded_files = []
                for file in os.listdir(self.download_dir):
                    if file.endswith(('.xlsx', '.xls')):
                        file_path = os.path.join(self.download_dir, file)
                        if time.time() - os.path.getmtime(file_path) < 30:
                            downloaded_files.append((file_path, os.path.getmtime(file_path)))
                
                if downloaded_files:
                    latest_file = max(downloaded_files, key=lambda x: x[1])[0]
                    
                    # Clean the filename
                    original_name = os.path.basename(latest_file)
                    cleaned_name = self._clean_filename(original_name)
                    
                    if cleaned_name != original_name:
                        new_path = os.path.join(self.download_dir, cleaned_name)
                        
                        if os.path.exists(new_path):
                            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                            name, ext = os.path.splitext(cleaned_name)
                            cleaned_name = f"{name}_{timestamp}{ext}"
                            new_path = os.path.join(self.download_dir, cleaned_name)
                        
                        os.rename(latest_file, new_path)
                        print(f"File downloaded via button click and cleaned: {new_path}")
                        return new_path
                    else:
                        print(f"File downloaded via button click: {latest_file}")
                        return latest_file
                    
            except Exception as e:
                print(f"Could not find or click download button: {e}")
            
            return None
            
        except Exception as e:
            print(f"Error downloading with Selenium: {e}")
            return None
        finally:
            self.close_driver()
    def download_file(self, url, filename=None):
        """
        Download file from the given URL
        First tries direct download, falls back to Selenium if needed
        Maintains original filename when possible
        
        Args:
            url (str): Download URL
            filename (str): Optional custom filename
            
        Returns:
            str: Path to downloaded file
        """
        # Try direct download first
        try:
            print(f"Attempting direct download from: {url}")
            
            # Get file with streaming to handle large files
            response = self.session.get(url, stream=True)
            response.raise_for_status()
            
            # Determine filename - prioritize maintaining original name
            if not filename:
                # Try to get filename from Content-Disposition header
                if 'content-disposition' in response.headers:
                    content_disp = response.headers['content-disposition']
                    filename_match = re.search(r'filename[^;=\n]*=(([\'"]).*?\2|[^;\n]*)', content_disp)
                    if filename_match:
                        filename = filename_match.group(1).strip('\'"')
                
                # Fall back to URL-based filename
                if not filename:
                    filename = url.split('/')[-1]
                    if not filename or '.' not in filename:
                        filename = "State_Treasury_Debt.xlsx"
                
                # If it's a generic attachment URL, use descriptive name
                if filename.startswith('attachment') or len(filename) < 5:
                    filename = "State_Treasury_Debt.xlsx"
            
            # Clean the filename and maintain original name structure
            filename = self._clean_filename(filename)
            
            # Only add timestamp if file already exists to avoid overwrites
            filepath = os.path.join(self.download_dir, filename)
            if os.path.exists(filepath):
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                name, ext = os.path.splitext(filename)
                filename = f"{name}_{timestamp}{ext}"
                filepath = os.path.join(self.download_dir, filename)
            
            # Download the file
            total_size = int(response.headers.get('content-length', 0))
            downloaded_size = 0
            
            with open(filepath, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
                        downloaded_size += len(chunk)
                        
                        # Show progress for large files
                        if total_size > 0:
                            progress = (downloaded_size / total_size) * 100
                            print(f"\rDownload progress: {progress:.1f}%", end='', flush=True)
            
            print(f"\nFile downloaded successfully: {filepath}")
            print(f"File size: {os.path.getsize(filepath)} bytes")
            return filepath
            
        except Exception as e:
            print(f"Direct download failed: {e}")
            print("Trying download with Selenium...")
            
            # Fall back to Selenium download
            return self.download_with_selenium(url)
    
    def _clean_filename(self, filename):
        """
        Clean filename while preserving original structure
        
        Args:
            filename (str): Original filename
            
        Returns:
            str: Cleaned filename
        """
        # Remove zero-width spaces and other problematic characters
        filename = filename.replace('\u200b', '')  # Zero-width space
        filename = filename.replace('\ufeff', '')  # BOM
        
        # Handle the specific case from the HTML: "State&ZeroWidthSpace;_Treasury&ZeroWidthSpace;_Debt.xlsx"
        if 'state' in filename.lower() and 'treasury' in filename.lower() and 'debt' in filename.lower():
            # Standardize to the expected format
            if not filename.startswith('State_Treasury_Debt'):
                filename = "State_Treasury_Debt.xlsx"
        
        # Remove any invalid characters for filesystem
        invalid_chars = '<>:"/\\|?*'
        for char in invalid_chars:
            filename = filename.replace(char, '_')
        
        return filename
    
    def download_state_treasury_debt(self):
        """
        Main method to download the State Treasury Debt file
        
        Returns:
            str: Path to downloaded file or None if failed
        """
        print("=== State Treasury Debt Downloader ===")
        print(f"Target URL: {self.base_url}")
        print(f"Download directory: {self.download_dir}")
        print("-" * 50)
        
        # Get the download link
        download_url = self.get_state_treasury_debt_link()
        
        if not download_url:
            print("Failed to find download link")
            return None
        
        # Download the file
        filepath = self.download_file(download_url)
        
        if filepath:
            print(f"SUCCESS: State Treasury Debt file downloaded to: {filepath}")
            return filepath
        else:
            print("FAILED: Could not download the file")
            return None

def main():
    """
    Main execution function
    """
    # Create downloader instance
    downloader = TreasuryDebtDownloader(download_dir="PEUL_downloads")
    
    try:
        # Download the file
        result = downloader.download_state_treasury_debt()
        
        if result:
            print(f"\nDownload completed successfully!")
            print(f"File location: {result}")
            
            # Additional info about the downloaded file
            file_size = os.path.getsize(result) / (1024 * 1024)  # Size in MB
            print(f"File size: {file_size:.2f} MB")
            print(f"Download time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        else:
            print("\nDownload failed. Please check the error messages above.")
    
    except KeyboardInterrupt:
        print("\nDownload interrupted by user")
        downloader.close_driver()
    except Exception as e:
        print(f"\nUnexpected error: {e}")
        downloader.close_driver()

if __name__ == "__main__":
    main()