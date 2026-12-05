#!/usr/bin/env python3
"""Synchronize the authoritative VBA module into the existing XLSM VBA project."""

from __future__ import annotations

import argparse
import math
import os
import tempfile
import zipfile
from pathlib import Path

import olefile
from oletools.olevba import VBA_Parser, VBA_Project

VBA_PART = "xl/vbaProject.bin"
CHUNK_SIZE = 3000


def _copy_token_bits(position: int) -> int:
    return max(4, (position - 1).bit_length())


def _compress_chunk(data: bytes) -> bytes:
    candidates: dict[bytes, list[int]] = {}
    tokens: list[tuple[bool, bytes]] = []
    position = 0

    while position < len(data):
        best_length = 0
        best_distance = 0
        if position + 3 <= len(data):
            key = data[position : position + 3]
            bit_count = _copy_token_bits(position) if position else 4
            max_distance = 1 << bit_count
            max_length = min(len(data) - position, (1 << (16 - bit_count)) + 2)
            for candidate in reversed(candidates.get(key, [])):
                distance = position - candidate
                if distance > max_distance:
                    break
                length = 3
                while (
                    length < max_length
                    and data[candidate + (length % distance)]
                    == data[position + length]
                ):
                    length += 1
                if length > best_length:
                    best_length = length
                    best_distance = distance
                    if length == max_length:
                        break

        if best_length >= 3:
            bit_count = _copy_token_bits(position)
            token = ((best_distance - 1) << (16 - bit_count)) | (best_length - 3)
            tokens.append((True, token.to_bytes(2, "little")))
            consumed = best_length
        else:
            tokens.append((False, data[position : position + 1]))
            consumed = 1

        for index in range(position, position + consumed):
            if index + 3 <= len(data):
                candidates.setdefault(data[index : index + 3], []).append(index)
        position += consumed

    compressed = bytearray()
    for token_index in range(0, len(tokens), 8):
        group = tokens[token_index : token_index + 8]
        flags = sum((1 << bit) for bit, (is_copy, _) in enumerate(group) if is_copy)
        compressed.append(flags)
        for _, payload in group:
            compressed.extend(payload)

    header = 0xB000 | (len(compressed) + 2 - 3)
    if len(compressed) + 2 > 4098:
        raise ValueError("Compressed VBA chunk exceeds the format limit.")
    return header.to_bytes(2, "little") + compressed


def _literal_chunk_size(length: int) -> int:
    return 2 + length + math.ceil(length / 8)


def _literal_whitespace_chunk(size: int) -> bytes:
    length = next(
        (candidate for candidate in range(1, 9) if _literal_chunk_size(candidate) == size),
        None,
    )
    if length is None:
        raise ValueError(f"Cannot encode a {size}-byte padding chunk.")
    content = (b"\r\n" + b" " * (length - 2)) if length >= 2 else b" "
    compressed = bytearray()
    for token_index in range(0, len(content), 8):
        group = content[token_index : token_index + 8]
        compressed.append(0)
        compressed.extend(group)
    header = 0xB000 | (len(compressed) + 2 - 3)
    return header.to_bytes(2, "little") + compressed


def _pad_stream(compressed: bytes, stream_size: int) -> bytes:
    remaining = stream_size - len(compressed)
    if remaining < 0:
        raise ValueError(
            f"New compressed VBA source needs {len(compressed)} bytes, "
            f"but the existing stream holds only {stream_size}."
        )
    result = bytearray(compressed)
    while remaining > 11:
        size = min(11, remaining)
        if remaining - size in (1, 2, 3):
            size -= 4 - (remaining - size)
        if size < 4:
            raise ValueError("Unable to pad the existing VBA stream safely.")
        result.extend(_literal_whitespace_chunk(size))
        remaining -= size
    if remaining:
        result.extend(_literal_whitespace_chunk(remaining))
    if len(result) != stream_size:
        raise AssertionError("VBA stream padding length mismatch.")
    return bytes(result)


def compress_source(source: str) -> bytes:
    source = source.replace("\r\n", "\n").replace("\r", "\n")
    if not source.endswith("\n"):
        source += "\n"
    data = source.replace("\n", "\r\n").encode("cp1252")
    stream = bytearray(b"\x01")
    for start in range(0, len(data), CHUNK_SIZE):
        stream.extend(_compress_chunk(data[start : start + CHUNK_SIZE]))
    return bytes(stream)


def _find_module(ole_bytes: bytes) -> tuple[str, int]:
    parser = VBA_Parser("vbaProject.bin", data=ole_bytes, disable_pcode=True)
    try:
        projects = parser.find_vba_projects()
        if not projects or len(projects) != 1:
            raise ValueError("Expected exactly one embedded VBA project.")
        root, project_path, dir_path = projects[0]
        project = VBA_Project(parser.ole_file, root, project_path, dir_path, relaxed=True)
        modules = list(project.parse_modules())
        matches = [
            (module_path, code)
            for module_path, filename, code in modules
            if "UpdateCashierDonationCounts" in code
        ]
        if len(matches) != 1:
            raise ValueError("Expected exactly one module containing the update macro.")
        module_path, _ = matches[0]
        return module_path, parser.ole_file.get_size(module_path)
    finally:
        parser.close()


def synchronize(workbook_path: Path, source_path: Path) -> None:
    source = source_path.read_text(encoding="cp1252")
    compressed = compress_source(source)
    with zipfile.ZipFile(workbook_path, "r") as original:
        if VBA_PART not in original.namelist():
            raise ValueError("The workbook does not contain xl/vbaProject.bin.")
        project_bytes = original.read(VBA_PART)

    module_path, stream_size = _find_module(project_bytes)
    while stream_size - len(compressed) in (1, 2, 3):
        source += "\n"
        compressed = compress_source(source)
    replacement = _pad_stream(compressed, stream_size)
    with tempfile.TemporaryDirectory(dir=workbook_path.parent) as temp_dir:
        temp_path = Path(temp_dir)
        project_path = temp_path / "vbaProject.bin"
        project_path.write_bytes(project_bytes)
        with olefile.OleFileIO(str(project_path), write_mode=True) as compound:
            compound.write_stream(module_path, replacement)

        updated_project = project_path.read_bytes()
        updated_module_path, updated_size = _find_module(updated_project)
        if updated_module_path != module_path or updated_size != stream_size:
            raise ValueError("The embedded VBA module structure changed unexpectedly.")
        verify_parser = VBA_Parser("vbaProject.bin", data=updated_project, disable_pcode=True)
        try:
            extracted = [
                code
                for _, _, filename, code in verify_parser.extract_macros()
                if "UpdateCashierDonationCounts" in code
            ]
            expected = source.replace("\r\n", "\n").replace("\r", "\n").strip()
            actual = (
                extracted[0].replace("\r\n", "\n").replace("\r", "\n").strip()
                if len(extracted) == 1
                else ""
            )
            if len(extracted) != 1 or actual != expected:
                raise ValueError("The updated embedded source does not match the .bas module.")
        finally:
            verify_parser.close()

        fd, output_name = tempfile.mkstemp(
            prefix=f".{workbook_path.name}.", suffix=".tmp", dir=workbook_path.parent
        )
        os.close(fd)
        output_path = Path(output_name)
        try:
            with zipfile.ZipFile(workbook_path, "r") as original:
                with zipfile.ZipFile(output_path, "w") as updated:
                    for item in original.infolist():
                        payload = updated_project if item.filename == VBA_PART else original.read(item)
                        updated.writestr(item, payload)
            with zipfile.ZipFile(output_path, "r") as check:
                if check.testzip() is not None:
                    raise ValueError("The updated XLSM package failed ZIP integrity checks.")
                if check.read(VBA_PART) != updated_project:
                    raise ValueError("The updated VBA project was not written to the XLSM.")
            os.replace(output_path, workbook_path)
        finally:
            output_path.unlink(missing_ok=True)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=Path("Foodbank_Donation_Counter.xlsm"))
    parser.add_argument("--source", type=Path, default=Path("Foodbank_Donation_Counter.bas"))
    args = parser.parse_args()
    synchronize(args.workbook.resolve(), args.source.resolve())
    print(f"Synchronized embedded VBA in {args.workbook}.")


if __name__ == "__main__":
    main()
