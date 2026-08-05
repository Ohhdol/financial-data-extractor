import subprocess
from pathlib import Path


def test_no_yahoo_references_remain():
    # Use portable path: repo root is tests/ parent
    repo_root = Path(__file__).resolve().parent.parent

    result = subprocess.run(
        ["grep", "-rl", "-i", "yahoo",
         "modules/comparable_analysis.py", "README.md", "README_combined_extractor.md"],
        capture_output=True, text=True, cwd=str(repo_root),
    )

    # Check returncode: 0 = matches found (should not happen), 1 = no matches (expected)
    # returncode 2 = grep error (e.g., file not found) — would write to stderr
    assert result.returncode in (0, 1), f"grep error (code {result.returncode}): {result.stderr}"
    assert result.stderr.strip() == "", f"grep error output: {result.stderr}"
    assert result.stdout.strip() == "", f"Yahoo references still found in: {result.stdout}"
