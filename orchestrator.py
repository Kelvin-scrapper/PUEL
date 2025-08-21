#!/usr/bin/env python3
"""
PUEL Treasury Debt Processing Orchestrator
Manages the complete workflow: download treasury debt files and process them into PUEL format
"""

import os
import sys
import logging
import argparse
from pathlib import Path
from datetime import datetime

# Import the individual modules
try:
    from main import TreasuryDebtDownloader
    import map as peul_processor
except ImportError as e:
    print(f"Error importing modules: {e}")
    print("Make sure main.py and map.py are in the same directory")
    sys.exit(1)

# Setup logging
logging.basicConfig(
    level=logging.INFO, 
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(f'orchestrator_{datetime.now().strftime("%Y%m%d_%H%M%S")}.log'),
        logging.StreamHandler()
    ]
)

class PEULOrchestrator:
    """Main orchestrator for the PUEL data processing pipeline"""
    
    def __init__(self, download_dir="downloads", output_dir="."):
        """
        Initialize the orchestrator
        
        Args:
            download_dir (str): Directory to save downloaded files
            output_dir (str): Directory to save processed output
        """
        self.download_dir = Path(download_dir)
        self.output_dir = Path(output_dir)
        self.downloader = TreasuryDebtDownloader(str(self.download_dir))
        
        # Ensure directories exist
        self.download_dir.mkdir(exist_ok=True)
        self.output_dir.mkdir(exist_ok=True)
        
        logging.info(f"Orchestrator initialized - Download: {self.download_dir}, Output: {self.output_dir}")
    
    def download_treasury_files(self):
        """Download treasury debt files using the main.py downloader"""
        logging.info("Starting treasury debt file download...")
        
        try:
            # Download the file using the main downloader method
            downloaded_file = self.downloader.download_state_treasury_debt()
            
            if downloaded_file:
                logging.info(f"Successfully downloaded file: {downloaded_file}")
                return [downloaded_file]  # Return as list for consistency
            else:
                logging.warning("No files were downloaded")
                return []
                
        except Exception as e:
            logging.error(f"Error during download: {e}")
            return []
        finally:
            # Clean up the driver
            if hasattr(self.downloader, 'driver') and self.downloader.driver:
                try:
                    self.downloader.close_driver()
                except:
                    pass
    
    def process_treasury_files(self, files=None):
        """Process downloaded files into PUEL format using map.py"""
        logging.info("Starting PUEL format processing...")
        
        try:
            if files:
                # Process specific files
                for file_path in files:
                    if Path(file_path).exists():
                        logging.info(f"Processing file: {file_path}")
                        # Change working directory temporarily to process the file
                        original_dir = os.getcwd()
                        os.chdir(Path(file_path).parent)
                        try:
                            peul_processor.main()
                        finally:
                            os.chdir(original_dir)
            else:
                # Process files in download directory
                logging.info(f"Processing files in directory: {self.download_dir}")
                original_dir = os.getcwd()
                os.chdir(self.download_dir)
                try:
                    peul_processor.main()
                finally:
                    os.chdir(original_dir)
            
            logging.info("PUEL processing completed successfully")
            return True
            
        except Exception as e:
            logging.error(f"Error during PUEL processing: {e}")
            return False
    
    def run_full_pipeline(self):
        """Execute the complete pipeline: download and process"""
        logging.info("Starting full PUEL data processing pipeline...")
        
        # Step 1: Download files
        downloaded_files = self.download_treasury_files()
        
        if not downloaded_files:
            logging.error("No files downloaded, cannot proceed with processing")
            return False
        
        # Step 2: Process files
        success = self.process_treasury_files(downloaded_files)
        
        if success:
            logging.info("Full pipeline completed successfully!")
            # Look for the output file
            output_file = self.download_dir / "PEUL_DATA.xlsx"
            if output_file.exists():
                logging.info(f"Output file created: {output_file}")
            return True
        else:
            logging.error("Pipeline completed with errors")
            return False
    
    def cleanup(self):
        """Clean up resources"""
        if hasattr(self.downloader, 'driver') and self.downloader.driver:
            self.downloader.driver.quit()

def main():
    """Main entry point with command line interface"""
    parser = argparse.ArgumentParser(description="PUEL Treasury Debt Processing Orchestrator")
    parser.add_argument("--download-only", action="store_true", help="Only download files, don't process")
    parser.add_argument("--process-only", action="store_true", help="Only process existing files, don't download")
    parser.add_argument("--download-dir", default="downloads", help="Directory for downloaded files")
    parser.add_argument("--output-dir", default=".", help="Directory for output files")
    
    args = parser.parse_args()
    
    # Create orchestrator
    orchestrator = PEULOrchestrator(args.download_dir, args.output_dir)
    
    try:
        if args.download_only:
            logging.info("Running download-only mode")
            downloaded_files = orchestrator.download_treasury_files()
            if downloaded_files:
                print(f"Downloaded {len(downloaded_files)} files to {args.download_dir}")
            else:
                print("No files were downloaded")
                
        elif args.process_only:
            logging.info("Running process-only mode")
            success = orchestrator.process_treasury_files()
            if success:
                print("Processing completed successfully")
            else:
                print("Processing failed")
                
        else:
            logging.info("Running full pipeline")
            success = orchestrator.run_full_pipeline()
            if success:
                print("Full pipeline completed successfully!")
            else:
                print("Pipeline failed")
                
    except KeyboardInterrupt:
        logging.info("Process interrupted by user")
        print("\nProcess interrupted by user")
    except Exception as e:
        logging.error(f"Unexpected error: {e}")
        print(f"Unexpected error: {e}")
    finally:
        orchestrator.cleanup()

if __name__ == "__main__":
    main()