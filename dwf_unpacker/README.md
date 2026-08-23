# DWF Unpacker

Safely extract a DocuWare DWF archive for inspection or editing:

```powershell
python -m dwf_unpacker input.dwf --output unpacked
```

The output directory must not exist. Before extraction, the tool verifies ZIP
readability and CRCs and rejects duplicate names, case collisions, absolute or
traversing paths, symbolic links, and file/directory collisions.

XML is not parsed by this tool. This is intentional: a DWF containing damaged
XML can still be unpacked and repaired before using the packer.

The unpacker writes no manifest or additional files. ZIP timestamps and other
archive metadata are therefore not preserved when the directory is repacked.
