#!/usr/bin/env python3
import sys
from ewf_utils import open_ewf_image, open_filesystem
import pytsk3


def search_files(directory, search_term, location=""):
    """Recursively search for files matching search_term."""
    for entry in directory:
        if entry.info.name.name in [b".", b".."]:
            continue

        try:
            fname = entry.info.name.name.decode("utf-8", "ignore")
        except Exception:
            fname = str(entry.info.name.name)

        if search_term.lower() in fname.lower():
            deleted = bool(entry.info.meta and entry.info.meta.flags & pytsk3.TSK_FS_META_FLAG_UNALLOC)
            print(f"[+] Found: {location}/{fname} (Deleted: {deleted})")

        # Recurse into subdirectories
        if entry.info.meta and entry.info.meta.type == pytsk3.TSK_FS_META_TYPE_DIR:
            try:
                subdir = entry.as_directory()
                search_files(subdir, search_term, location=f"{location}/{fname}")
            except Exception:
                continue


def main(image_file, search_term):
    img_info = open_ewf_image(image_file)
    fs = open_filesystem(img_info, verbose=True, show_progress=True)

    print("[*] Searching root filesystem...")
    root_dir = fs.open_dir("/")
    search_files(root_dir, search_term, location="")

    # Try searching $OrphanFiles
    try:
        print("[*] Searching $OrphanFiles...")
        orphan_dir = fs.open_dir(path="/$OrphanFiles")
        search_files(orphan_dir, search_term, location="$/OrphanFiles")
    except Exception:
        print("[-] $OrphanFiles not present or not accessible.")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(f"Usage: {sys.argv[0]} <image.E01> <filename>")
        sys.exit(1)

    main(sys.argv[1], sys.argv[2])
