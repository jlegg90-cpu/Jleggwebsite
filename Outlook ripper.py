import win32com.client
import csv
import os
import tkinter as tk
from tkinter import filedialog

def get_pst_file():
    print("[*] Opening file selector...")
    root = tk.Tk()
    root.withdraw() # Hide the main tkinter window
    file_path = filedialog.askopenfilename(
        title="Select your Outlook Archive (.pst)",
        filetypes=[("Outlook Data Files", "*.pst"), ("All Files", "*.*")]
    )
    return file_path

def get_identities_from_pst():
    pst_path = get_pst_file()
    
    if not pst_path:
        print("[!] No file selected. Exiting.")
        return

    output_file = os.path.join(os.path.dirname(pst_path), "extracted_identities.csv")

    # Connect to Outlook
    print("[*] Connecting to Outlook...")
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    
    try:
        outlook.AddStore(pst_path)
        print(f"[*] Mounted: {pst_path}")
    except Exception as e:
        print(f"[!] Failed to mount PST. Is it already open in Outlook? Error: {e}")
        return

    # Find the store object
    pst_store = None
    for store in outlook.Stores:
        if store.FilePath and os.path.normpath(store.FilePath) == os.path.normpath(pst_path):
            pst_store = store
            break
    
    if not pst_store:
        print("[!] Could not locate the mounted PST store object.")
        return

    root_folder = pst_store.GetRootFolder()
    identities = set()

    print("[*] Crawling folders... this may take a moment.")
    
    def clean_name(name_str):
        # Helper to split "John Doe" into "John", "Doe"
        if not name_str: return "", ""
        if " " in name_str:
            parts = name_str.split(" ")
            return parts[0], " ".join(parts[1:])
        return name_str, ""

    def process_folder(folder):
        print(f"    Scanning: {folder.Name}")
        try:
            for item in folder.Items:
                try:
                    # --- 1. CONTACTS (Class 40) ---
                    if item.Class == 40: 
                        fname = getattr(item, "FirstName", "") or ""
                        lname = getattr(item, "LastName", "") or ""
                        email = getattr(item, "Email1Address", "") or ""
                        if email and "@" in email:
                            identities.add((fname, lname, email, "Contact Card"))

                    # --- 2. EMAILS (Class 43) ---
                    elif item.Class == 43:
                        # A. The Sender
                        s_name = getattr(item, "SenderName", "") or ""
                        s_email = getattr(item, "SenderEmailAddress", "") or ""
                        
                        if s_email and "@" in s_email:
                            fn, ln = clean_name(s_name)
                            identities.add((fn, ln, s_email, "Email Sender"))

                        # B. The Recipients (To/CC/BCC)
                        # This checks everyone you sent to, or who was CC'd on emails you received
                        for recip in item.Recipients:
                            try:
                                r_email = recip.Address
                                r_name = recip.Name
                                
                                # Filter out internal Exchange strings (look for @ symbol)
                                if r_email and "@" in r_email:
                                    fn, ln = clean_name(r_name)
                                    identities.add((fn, ln, r_email, "Email Recipient"))
                            except:
                                continue

                except Exception:
                    continue 

            for subfolder in folder.Folders:
                process_folder(subfolder)
                
        except Exception as e:
            print(f"[!] skipped folder {folder.Name}: {e}")

    # Start the crawl
    process_folder(root_folder)

    # Detach PST
    try:
        outlook.RemoveStore(root_folder)
        print("[*] PST detached.")
    except:
        print("[!] Note: You may need to close the PST manually in Outlook sidebar.")

    # Write CSV
    print(f"[*] Writing {len(identities)} unique people to {output_file}...")
    try:
        with open(output_file, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(["First Name", "Last Name", "Email", "Source"])
            writer.writerows(identities)
        print(f"[*] SUCCESS! File saved at: {output_file}")
    except Exception as e:
        print(f"[!] Could not write file: {e}")

if __name__ == "__main__":
    get_identities_from_pst()