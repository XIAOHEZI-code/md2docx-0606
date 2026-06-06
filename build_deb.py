import os
import shutil
import subprocess
import sys

def build_binary():
    print("=== Step 1: Running PyInstaller to build standalone binary ===")
    
    # Auto-decompress pandoc.gz if pandoc is missing
    pandoc_path = "bin/pandoc"
    pandoc_gz_path = "bin/pandoc.gz"
    if not os.path.exists(pandoc_path) and os.path.exists(pandoc_gz_path):
        import gzip
        print(f"Decompressing {pandoc_gz_path} to {pandoc_path}...")
        with gzip.open(pandoc_gz_path, "rb") as f_in:
            with open(pandoc_path, "wb") as f_out:
                shutil.copyfileobj(f_in, f_out)
        os.chmod(pandoc_path, 0o755)

    pyinstaller_bin = "../xiaoye/env_xiaoye/bin/pyinstaller"
    
    if not os.path.exists(pyinstaller_bin):
        print(f"Error: PyInstaller not found at {pyinstaller_bin}")
        sys.exit(1)
        
    cmd = [
        pyinstaller_bin,
        "--onefile",
        "--paths", ".",
        "--add-data", "bin/pandoc:bin",
        "src/cli.py",
        "--name", "md2docx-0606",
        "--clean"
    ]
    
    print(f"Running: {' '.join(cmd)}")
    result = subprocess.run(cmd, capture_output=True, text=True)
    if result.returncode != 0:
        print(f"PyInstaller build failed:\n{result.stderr}")
        sys.exit(1)
        
    print("Binary compiled successfully at dist/md2docx-0606")

def build_deb_package():
    print("\n=== Step 2: Staging Debian package directory structure ===")
    staging_dir = "build_deb"
    
    # Clean up previous builds
    if os.path.exists(staging_dir):
        shutil.rmtree(staging_dir)
        
    debian_dir = os.path.join(staging_dir, "DEBIAN")
    bin_dir = os.path.join(staging_dir, "usr/local/bin")
    
    os.makedirs(debian_dir, exist_ok=True)
    os.makedirs(bin_dir, exist_ok=True)
    
    # 1. Create DEBIAN/control
    control_content = """Package: md2docx-0606
Version: 1.0.0
Section: utils
Priority: optional
Architecture: amd64
Maintainer: Xiaohezi <xiaohezi@localhost>
Description: Standalone one-key Markdown to DOCX converter with embedded Pandoc and styles.
"""
    with open(os.path.join(debian_dir, "control"), "w", encoding="utf-8") as f:
        f.write(control_content)
        
    print("Created DEBIAN/control")
    
    # 2. Copy binary to usr/local/bin
    compiled_bin = "dist/md2docx-0606"
    target_bin = os.path.join(bin_dir, "md2docx-0606")
    
    if not os.path.exists(compiled_bin):
        print(f"Error: Compiled binary {compiled_bin} not found.")
        sys.exit(1)
        
    shutil.copy2(compiled_bin, target_bin)
    os.chmod(target_bin, 0o755)
    print(f"Copied binary to {target_bin} with 755 permissions.")
    
    # 3. Build deb package
    print("\n=== Step 3: Compiling .deb package using dpkg-deb ===")
    cmd = ["dpkg-deb", "--build", staging_dir, "md2docx-0606.deb"]
    print(f"Running: {' '.join(cmd)}")
    result = subprocess.run(cmd, capture_output=True, text=True)
    if result.returncode != 0:
        print(f"dpkg-deb build failed:\n{result.stderr}")
        sys.exit(1)
        
    print("Debian package created successfully: md2docx-0606.deb")
    
    # Clean up staging dir
    shutil.rmtree(staging_dir, ignore_errors=True)
    print("Cleaned up staging folder.")

if __name__ == "__main__":
    build_binary()
    build_deb_package()
