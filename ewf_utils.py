#!/usr/bin/env python3
"""
Shared utilities for working with EWF (E01) forensic disk images.
"""
import sys

# Try to import pyewf (Kali may use libewf instead)
try:
    import pyewf
except ImportError:
    try:
        import libewf as pyewf
    except ImportError:
        print("[-] Neither pyewf nor libewf found. Install with: sudo apt install python3-libewf")
        sys.exit(1)

import pytsk3
from tqdm import tqdm


class EWFFileLikeObject(pytsk3.Img_Info):
    """
    Wrapper class to expose an EWF handle as a file-like object for pytsk3.

    This class adapts the pyewf handle interface to the pytsk3.Img_Info interface,
    allowing pytsk3 to read data from EWF forensic images.
    """

    def __init__(self, ewf_handle):
        """
        Initialize the EWF file-like object wrapper.

        Args:
            ewf_handle: A pyewf.handle() object that has been opened
        """
        self._ewf_handle = ewf_handle
        super().__init__()

    def read(self, offset, size):
        """
        Read data from the EWF image at a specific offset.

        Args:
            offset: Byte offset to read from
            size: Number of bytes to read

        Returns:
            Bytes read from the image
        """
        self._ewf_handle.seek(offset)
        return self._ewf_handle.read(size)

    def get_size(self):
        """
        Get the total size of the media in the EWF image.

        Returns:
            Size in bytes
        """
        return self._ewf_handle.get_media_size()


def open_ewf_image(image_path):
    """
    Open an EWF (E01) image and return a pytsk3-compatible image object.

    Args:
        image_path: Path to the EWF image file (e.g., "evidence.E01")

    Returns:
        EWFFileLikeObject instance that can be used with pytsk3

    Example:
        >>> img = open_ewf_image("evidence.E01")
        >>> fs = pytsk3.FS_Info(img)
    """
    filenames = pyewf.glob(image_path)
    ewf_handle = pyewf.handle()
    ewf_handle.open(filenames)
    return EWFFileLikeObject(ewf_handle)


def open_filesystem(img_info, verbose=False, show_progress=False):
    """
    Open a filesystem from an image, handling both direct and partitioned images.

    Attempts to open the image as a filesystem directly. If that fails,
    it scans for partitions and attempts to open the first valid NTFS/FAT partition.

    Args:
        img_info: pytsk3.Img_Info object (e.g., from open_ewf_image())
        verbose: If True, print partition information
        show_progress: If True, show progress bar when scanning partitions

    Returns:
        pytsk3.FS_Info object representing the filesystem

    Raises:
        Exception: If no valid filesystem is found

    Example:
        >>> img = open_ewf_image("evidence.E01")
        >>> fs = open_filesystem(img, verbose=True, show_progress=True)
    """
    try:
        return pytsk3.FS_Info(img_info)
    except OSError:
        if verbose:
            print("[*] Direct filesystem open failed, scanning partitions...")

        vol = pytsk3.Volume_Info(img_info)

        # Convert volume to list to get length for progress bar
        partitions = list(vol)

        # Iterate with optional progress bar
        iterator = tqdm(partitions, desc="Scanning partitions", disable=not show_progress)

        for part in iterator:
            desc = part.desc.decode("utf-8", "ignore")
            if verbose:
                print(f" - Partition {part.addr}: {desc}, start={part.start}, length={part.len}")

            # Check for known filesystem partitions
            if "NTFS" in desc or "FAT" in desc or "Basic data" in desc or "Unallocated" in desc:
                offset = part.start * 512  # sectors → bytes
                if verbose:
                    print(f"[*] Trying partition {part.addr} at offset {offset}")
                if show_progress:
                    iterator.set_postfix_str(f"Trying partition {part.addr}")
                try:
                    return pytsk3.FS_Info(img_info, offset=offset)
                except OSError:
                    continue

        raise Exception("[-] No valid NTFS/FAT filesystem found in partitions.")
