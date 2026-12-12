#!/usr/bin/env python
# coding: utf-8

# In[13]:


#unzip file
from pathlib import Path
import zipfile

folder = Path(input("insert folder : ").strip())
zips = [f for f in folder.rglob("*") if f.suffix.lower() == ".zip"]
print(len(zips), "zip files found")

if len(zips) == 0:
    print("nothing to do")
else:
    userWantToContinue = input(f"Extract all {len(zips)} ZIP files? (yes/no):").strip().lower()
    while userWantToContinue not in ("yes", "no"):
        userWantToContinue = input("yes/no :").strip().lower()

    if userWantToContinue == "yes":
        userWantToDelete = input(f"Delete all {len(zips)} ZIP files after extracting them? (yes/no): ").strip().lower()
        while userWantToDelete not in ("yes", "no"):
            userWantToDelete = input("yes/no :").strip().lower()

        extracted = 0
        deleted = 0
        for z in zips:
            target = z.with_suffix("")
            try:
                with zipfile.ZipFile(z) as zf:
                    zf.extractall(target)
            except (zipfile.BadZipFile, OSError) as error:
                print(f"Could not extract {z}: {error}")
                continue
            extracted += 1

            if userWantToDelete == "yes":
                try:
                    z.unlink()
                except OSError as error:
                    print(f"Could not delete {z}: {error}")
                    continue
                deleted += 1

        print(f"Extracted {extracted} ZIP files.")
        print(f"Deleted {deleted} ZIP files.")
    else:
        print("cancelled")

