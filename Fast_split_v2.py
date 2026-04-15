import os
import subprocess

# --- CONFIGURATION ---
FFMPEG_PATH = r"C:\yt-dlp\ffmpeg.exe"
TARGET_FOLDER = r"C:\yt-dlp"

# 55 Minutes * 60 Seconds = 3300 seconds
SEGMENT_TIME = 3300 
# ---------------------

def batch_split_smart_segmenter():
    print("--- YOTO SMART SEGMENTER (NO GAPS) ---")
    
    # Find all MP3s
    files = [f for f in os.listdir(TARGET_FOLDER) if f.lower().endswith('.mp3')]
    
    # Filter out files that already look like parts (Part001, Part002, etc.)
    source_files = [f for f in files if "Part" not in f]

    if not source_files:
        print(f"No source MP3 files found in {TARGET_FOLDER}!")
        return

    for filename in source_files:
        file_path = os.path.join(TARGET_FOLDER, filename)
        base_name = os.path.splitext(filename)[0]
        
        # Define the output pattern (e.g., Fablehaven_Part001.mp3)
        # %03d tells FFmpeg to number them 001, 002, 003...
        output_pattern = os.path.join(TARGET_FOLDER, f"{base_name}_Part%03d.mp3")

        print(f"Processing: {filename}")
        print(" -> Using FFmpeg Smart Segmenter...")
        print(" -> This guarantees NO MISSING AUDIO between parts.")
        print(" -> Re-encoding to 96k for Yoto compatibility.")
        print(" -> Please wait (approx 10-15 mins)...")

        # THE MAGIC COMMAND
        # -f segment: Activates the automatic splitter
        # -segment_time 3300: Split every 55 mins
        # -reset_timestamps 1: Ensures every file starts at 0:00 (Crucial for Yoto)
        # -segment_start_number 1: Starts numbering at Part001 instead of Part000
        cmd = [
            FFMPEG_PATH,
            "-i", file_path,          # Input
            "-f", "segment",          # Use Smart Segmenter
            "-segment_time", str(SEGMENT_TIME), # 55 mins
            "-c:a", "libmp3lame",     # Re-encode (Fix Yoto 95% bug)
            "-b:a", "96k",            # Constant Bitrate
            "-reset_timestamps", "1", # Reset clocks
            "-segment_start_number", "1", # Start at Part 1
            output_pattern            # Output filename pattern
        ]

        # Run it
        try:
            subprocess.run(cmd, check=True)
            print(f" -> Done! Files created: {base_name}_Part001.mp3, etc.")
        except subprocess.CalledProcessError as e:
            print(f"ERROR processing {filename}: {e}")

if __name__ == "__main__":
    batch_split_smart_segmenter()
    print("\nAll done! These files will have no gaps.")