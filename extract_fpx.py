import datetime
from fractions import Fraction
import os
import re
import shutil
import struct
import subprocess
from pathlib import Path
import olefile
import piexif
from PIL import Image

# --- CONFIGURATION ---
IMAGE_FORMAT = "JPEG"
JPEG_QUALITY = 95
CONVERT_AUDIO_WITH_FFMPEG = True


def preserve_timestamps(src: Path, dst: Path):
    """Copy filesystem access and modification timestamps from src to dst."""
    stat = src.stat()
    os.utime(dst, (stat.st_atime, stat.st_mtime))


def to_rational(val: float, max_denom: int = 10000) -> tuple[int, int]:
    """Convert a float into a positive EXIF (numerator, denominator) tuple."""
    frac = Fraction(float(val)).limit_denominator(max_denom)
    return (abs(frac.numerator), abs(frac.denominator))


def to_srational(val: float, max_denom: int = 1000) -> tuple[int, int]:
    """Convert a float into a signed EXIF (numerator, denominator) tuple."""
    frac = Fraction(float(val)).limit_denominator(max_denom)
    return (frac.numerator, frac.denominator)


def clean_str(val) -> str:
    """Safely convert OLE property values (bytes or str) to clean ASCII/UTF-8 text."""
    if isinstance(val, bytes):
        val = val.decode("utf-8", errors="ignore")
    if isinstance(val, str):
        return val.replace("\x00", "").strip()
    return ""


def extract_fpx_metadata(fpx_path: Path) -> dict:
    """Extract timestamps, camera info, exposure settings, and user text from FPX OLE streams."""
    meta_out = {
        "capture_dt": None,
        "make": "",
        "model": "",
        "software": "",
        "exposure_time": None,
        "f_number": None,
        "focal_length": None,
        "iso": None,
        "flash": None,
        "exposure_bias": None,
        "description": "",
        "artist": "",
        "copyright": "",
        "user_comments": [],
    }

    if not olefile.isOleFile(fpx_path):
        return meta_out

    with olefile.OleFileIO(fpx_path) as ole:
        # 1. Standard OLE SummaryInformation (timestamps + user title/author/comments)
        ole_meta = ole.get_metadata()
        for attr in ("create_time", "last_saved_time"):
            val = getattr(ole_meta, attr, None)
            if isinstance(val, datetime.datetime) and val.year > 1970:
                meta_out["capture_dt"] = val
                break

        for attr, key in (("title", "description"), ("subject", "description"), ("author", "artist")):
            txt = clean_str(getattr(ole_meta, attr, None))
            if txt and not meta_out[key]:
                meta_out[key] = txt

        comments_txt = clean_str(getattr(ole_meta, "comments", None))
        if comments_txt:
            meta_out["user_comments"].append(comments_txt)

        # 2. Scan all OLE property set streams (\x05SummaryInformation, \x05Image Info, etc.)
        for stream_path in ole.listdir(streams=True, storages=False):
            leaf = stream_path[-1].lower()
            if not stream_path[-1].startswith("\x05"):
                continue

            try:
                props = ole.getproperties(stream_path, convert_time=True)
            except Exception:
                continue

            if "summaryinformation" in leaf:
                if not meta_out["capture_dt"]:
                    for pid in (12, 13):
                        val = props.get(pid)
                        if isinstance(val, datetime.datetime) and val.year > 1970:
                            meta_out["capture_dt"] = val
                            break
                for pid in (2, 3, 6):  # Title, Subject, Comments
                    txt = clean_str(props.get(pid))
                    if txt and txt not in meta_out["user_comments"]:
                        meta_out["user_comments"].append(txt)

            elif "image info" in leaf:
                # Standard FlashPix Image Info Property IDs (PIDs)
                # 0x22000001 (570425345): Camera Manufacturer Name
                # 0x22000002 (570425346): Camera Model Name
                # 0x23000000 (587202560): Capture Date/Time
                # 0x23000001 (587202561): Exposure Time (float, sec)
                # 0x23000002 (587202562): F-Number (float)
                # 0x23000003 (587202563): Exposure Program
                # 0x23000004 (587202564): Brightness Value
                # 0x23000005 (587202565): Exposure Bias Value
                # 0x23000007 (587202567): Subject Distance
                # 0x23000009 (587202569): Flash (bool/int)
                # 0x2300000A (587202570): Focal Length (float, mm)
                # 0x2300000F (587202575): ISO Speed Rating
                # 0x21000000 (553648128): File Source / Software
                # 0x21000004 (553648132): Copyright Notice
                # 0x21000005 (553648133): Caption / Image Description
                if not meta_out["make"]:
                    meta_out["make"] = clean_str(props.get(0x22000001))
                if not meta_out["model"]:
                    meta_out["model"] = clean_str(props.get(0x22000002))
                if not meta_out["software"]:
                    meta_out["software"] = clean_str(props.get(0x21000000))
                if not meta_out["copyright"]:
                    meta_out["copyright"] = clean_str(props.get(0x21000004))

                caption = clean_str(props.get(0x21000005))
                if caption:
                    meta_out["description"] = caption

                if not meta_out["capture_dt"]:
                    dt_val = props.get(0x23000000)
                    if isinstance(dt_val, datetime.datetime) and dt_val.year > 1970:
                        meta_out["capture_dt"] = dt_val

                exp = props.get(0x23000001)
                if isinstance(exp, (int, float)) and exp > 0:
                    meta_out["exposure_time"] = float(exp)

                fnum = props.get(0x23000002)
                if isinstance(fnum, (int, float)) and fnum > 0:
                    meta_out["f_number"] = float(fnum)

                ebias = props.get(0x23000005)
                if isinstance(ebias, (int, float)):
                    meta_out["exposure_bias"] = float(ebias)

                flash = props.get(0x23000009)
                if isinstance(flash, (int, bool)):
                    meta_out["flash"] = 1 if flash else 0

                fl = props.get(0x2300000A)
                if isinstance(fl, (int, float)) and fl > 0:
                    meta_out["focal_length"] = float(fl)

                iso = props.get(0x2300000F)
                if isinstance(iso, (int, float)) and iso > 0:
                    meta_out["iso"] = int(iso)

            # 3. Parse proprietary Kodak MakerNote stream (\x05KDC_...)
            elif "kdc_" in leaf:
                try:
                    raw_kdc = ole.openstream(stream_path).read()
                    ascii_strings = [
                        s.decode("ascii", errors="ignore").strip()
                        for s in re.findall(b"[ -~]{4,}", raw_kdc)
                    ]
                    for s in ascii_strings:
                        if "kodak" in s.lower() and not meta_out["make"]:
                            meta_out["make"] = "Eastman Kodak Company"
                        if re.search(r"\bDC\d{3,4}\b", s, re.IGNORECASE) and not meta_out["model"]:
                            meta_out["model"] = s
                        elif s.startswith(("V", "v")) and any(c.isdigit() for c in s) and not meta_out["software"]:
                            meta_out["software"] = s
                except Exception:
                    pass

    # Fallback camera Make for Kodak DC-series FPX files if model was detected
    if meta_out["model"] and not meta_out["make"] and "dc" in meta_out["model"].lower():
        meta_out["make"] = "Eastman Kodak Company"

    return meta_out


def build_exif_bytes(meta: dict, fallback_dt: datetime.datetime) -> bytes:
    """Build standard EXIF binary block from extracted FPX metadata."""
    capture_dt = meta["capture_dt"] or fallback_dt
    exif_str = capture_dt.strftime("%Y:%m:%d %H:%M:%S").encode("ascii")

    zeroth_ifd = {
        piexif.ImageIFD.DateTime: exif_str,
    }
    if meta["make"]:
        zeroth_ifd[piexif.ImageIFD.Make] = meta["make"].encode("utf-8")
    if meta["model"]:
        zeroth_ifd[piexif.ImageIFD.Model] = meta["model"].encode("utf-8")
    if meta["software"]:
        zeroth_ifd[piexif.ImageIFD.Software] = meta["software"].encode("utf-8")
    if meta["description"]:
        zeroth_ifd[piexif.ImageIFD.ImageDescription] = meta["description"].encode("utf-8")
    if meta["artist"]:
        zeroth_ifd[piexif.ImageIFD.Artist] = meta["artist"].encode("utf-8")
    if meta["copyright"]:
        zeroth_ifd[piexif.ImageIFD.Copyright] = meta["copyright"].encode("utf-8")

    exif_ifd = {
        piexif.ExifIFD.DateTimeOriginal: exif_str,
        piexif.ExifIFD.DateTimeDigitized: exif_str,
    }
    if meta["exposure_time"]:
        exif_ifd[piexif.ExifIFD.ExposureTime] = to_rational(meta["exposure_time"], max_denom=100000)
    if meta["f_number"]:
        exif_ifd[piexif.ExifIFD.FNumber] = to_rational(meta["f_number"], max_denom=100)
    if meta["focal_length"]:
        exif_ifd[piexif.ExifIFD.FocalLength] = to_rational(meta["focal_length"], max_denom=100)
    if meta["iso"]:
        exif_ifd[piexif.ExifIFD.ISOSpeedRatings] = int(meta["iso"])
    if meta["flash"] is not None:
        exif_ifd[piexif.ExifIFD.Flash] = int(meta["flash"])
    if meta["exposure_bias"] is not None:
        exif_ifd[piexif.ExifIFD.ExposureBiasValue] = to_srational(meta["exposure_bias"], max_denom=100)

    # Combine any user comments into EXIF UserComment (ASCII header + text)
    unique_comments = []
    for c in meta["user_comments"]:
        if c and c != meta["description"] and c not in unique_comments:
            unique_comments.append(c)
    if unique_comments:
        joined = " | ".join(unique_comments).encode("ascii", errors="ignore")
        exif_ifd[piexif.ExifIFD.UserComment] = b"ASCII\x00\x00\x00" + joined

    return piexif.dump({"0th": zeroth_ifd, "Exif": exif_ifd})


def is_audio_stream(stream_path: list[str], header_bytes: bytes) -> bool:
    """Detect audio streams by OLE path name or file magic bytes."""
    path_str = "/".join(stream_path).lower()
    if any(k in path_str for k in ("audio", "sound", "voice", "wave", "snd")):
        return True
    if header_bytes.startswith((b"RIFF", b"ID3", b"OggS", b"fLaC", b"\xff\xfb", b"\xff\xf3")):
        return True
    return False


def extract_fpx_file(fpx_path: Path, out_dir: Path) -> int:
    """Extract image with full EXIF metadata and any audio streams."""
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = fpx_path.stem
    print(f"Processing: {fpx_path.name}")

    meta = extract_fpx_metadata(fpx_path)
    fallback_dt = datetime.datetime.fromtimestamp(fpx_path.stat().st_mtime)
    effective_dt = meta["capture_dt"] or fallback_dt

    # Log discovered metadata
    details = [f"Date: {effective_dt.strftime('%Y-%m-%d %H:%M:%S')}"]
    if meta["model"]:
        details.append(f"Camera: {meta['model']}")
    if meta["exposure_time"]:
        shutter = f"1/{round(1/meta['exposure_time'])}s" if meta["exposure_time"] < 1 else f"{meta['exposure_time']:.1f}s"
        details.append(f"Shutter: {shutter}")
    if meta["f_number"]:
        details.append(f"f/{meta['f_number']:.1f}")
    if meta["focal_length"]:
        details.append(f"{meta['focal_length']:.1f}mm")
    if meta["iso"]:
        details.append(f"ISO {meta['iso']}")
    if meta["description"] or meta["user_comments"]:
        note = meta["description"] or " | ".join(meta["user_comments"])
        details.append(f"Note: '{note}'")
    print(f"  [META] {' | '.join(details)}")

    # 1. Extract Image via Pillow + Embed EXIF via piexif
    try:
        with Image.open(fpx_path) as img:
            if img.mode not in ("RGB", "L"):
                img = img.convert("RGB")
            ext = ".jpg" if IMAGE_FORMAT.upper() == "JPEG" else ".png"
            img_out = out_dir / f"{stem}{ext}"

            save_kwargs = {}
            if IMAGE_FORMAT.upper() == "JPEG":
                save_kwargs["quality"] = JPEG_QUALITY
                save_kwargs["exif"] = build_exif_bytes(meta, fallback_dt)

            img.save(img_out, format=IMAGE_FORMAT, **save_kwargs)
            preserve_timestamps(fpx_path, img_out)
            print(f"  [OK] Saved -> {img_out.name}")
    except Exception as e:
        print(f"  [WARN] Could not extract image with Pillow ({e})")

    # 2. Inspect OLE Streams & Extract Audio
    if not olefile.isOleFile(fpx_path):
        print("  [WARN] Not a valid OLE file; skipping stream inspection.")
        return 0

    audio_count = 0
    with olefile.OleFileIO(fpx_path) as ole:
        for stream_path in ole.listdir(streams=True, storages=False):
            leaf = stream_path[-1]
            if leaf.startswith("\x05") or "subimage" in "/".join(stream_path).lower():
                continue

            with ole.openstream(stream_path) as stream:
                header = stream.read(16)
                if is_audio_stream(stream_path, header):
                    stream.seek(0)
                    raw_data = stream.read()
                    audio_count += 1
                    suffix = f"_{audio_count}" if audio_count > 1 else ""
                    raw_out = out_dir / f"{stem}{suffix}_raw.bin"
                    raw_out.write_bytes(raw_data)
                    preserve_timestamps(fpx_path, raw_out)
                    print(f"  [AUDIO FOUND] Stream {stream_path} -> {raw_out.name}")

                    if CONVERT_AUDIO_WITH_FFMPEG and shutil.which("ffmpeg"):
                        wav_out = out_dir / f"{stem}{suffix}.wav"
                        res = subprocess.run(
                            ["ffmpeg", "-y", "-loglevel", "error", "-i", str(raw_out), str(wav_out)],
                            capture_output=True,
                        )
                        if res.returncode == 0 and wav_out.exists():
                            preserve_timestamps(fpx_path, wav_out)
                            raw_out.unlink()
                            print(f"  [OK] Converted audio -> {wav_out.name}")

    return audio_count


def prompt_path(prompt_text: str, must_exist: bool = False) -> Path:
    """Prompt the user for a folder path, stripping surrounding quotes."""
    while True:
        raw = input(prompt_text).strip().strip('"').strip("'")
        if not raw:
            print("  Path cannot be empty. Please try again.")
            continue
        p = Path(raw).expanduser()
        if must_exist and not p.is_dir():
            print(f"  Folder not found: {p}. Please check the path and try again.")
            continue
        return p


def main():
    print("=== Kodak FPX Batch Extractor ===\n")
    input_dir = prompt_path("Paste SOURCE folder path (containing .FPX files): ", must_exist=True)
    output_dir = prompt_path("Paste DESTINATION folder path: ", must_exist=False)

    fpx_files = sorted(
        p for p in input_dir.rglob("*") if p.is_file() and p.suffix.lower() == ".fpx"
    )

    if not fpx_files:
        print(f"\nNo .fpx files found in {input_dir.resolve()}")
        return

    print(f"\nFound {len(fpx_files)} .FPX file(s). Starting extraction...\n")
    files_with_audio: list[tuple[Path, int]] = []

    for fpx_path in fpx_files:
        rel_parent = fpx_path.parent.relative_to(input_dir)
        target_dir = output_dir / rel_parent
        audio_found = extract_fpx_file(fpx_path, target_dir)
        if audio_found > 0:
            files_with_audio.append((fpx_path.relative_to(input_dir), audio_found))

    print("\n" + "=" * 40)
    print("BATCH SUMMARY")
    print("=" * 40)
    print(f"Total FPX files processed : {len(fpx_files)}")
    print(f"Files with audio streams  : {len(files_with_audio)}")
    if files_with_audio:
        print("\nAudio recordings extracted from:")
        for rel_path, count in files_with_audio:
            print(f"  - {rel_path} ({count} stream{'s' if count > 1 else ''})")
    else:
        print("Result: No embedded audio recordings were present in this batch.")
    print("=" * 40)


if __name__ == "__main__":
    main()