import os
from PIL import Image
from pillow_heif import register_heif_opener

# 1. Register the HEIC opener so Pillow can handle these files
register_heif_opener()

def convert_heic_to_jpg():
    # 2. Ask the user for the folder location
    print("--- HEIC to JPG Converter ---")
    folder_path = input("Paste the path to your folder: ").strip().strip('"') # Removes quotes if you drag-and-drop

    if not os.path.exists(folder_path):
        print(f"Error: The folder '{folder_path}' does not exist.")
        return

    # 3. Setup counters
    converted_count = 0
    errors = 0

    print(f"\nScanning '{folder_path}' for HEIC files...\n")

    # 4. Loop through files in the folder
    for filename in os.listdir(folder_path):
        # Check for both .heic and .HEIC (case insensitive)
        if filename.lower().endswith(".heic"):
            
            full_path = os.path.join(folder_path, filename)
            target_name = os.path.splitext(filename)[0] + ".jpg"
            target_path = os.path.join(folder_path, target_name)

            # Skip if the JPG already exists to save time
            if os.path.exists(target_path):
                print(f"Skipping (JPG exists): {filename}")
                continue

            try:
                # Open HEIC and convert to RGB (required for JPG)
                image = Image.open(full_path)
                image.convert("RGB").save(target_path, "JPEG", quality=95)
                
                print(f"[OK] Converted: {filename} -> {target_name}")
                converted_count += 1
                
            except Exception as e:
                print(f"[ERROR] Could not convert {filename}: {e}")
                errors += 1

    # 5. Final Summary
    print("-" * 30)
    print(f"Done! Converted: {converted_count} images.")
    if errors > 0:
        print(f"Errors encountered: {errors}")
    input("\nPress Enter to exit...")

if __name__ == "__main__":
    convert_heic_to_jpg()