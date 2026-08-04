import subprocess


def test_no_yahoo_references_remain():
    result = subprocess.run(
        ["grep", "-rln", "-i", "yahoo",
         "modules/comparable_analysis.py", "README.md", "README_combined_extractor.md"],
        capture_output=True, text=True, cwd="/Users/seokjunoh/Desktop/financial-data-extractor-sap/.claude/worktrees/fin-extractor-impl",
    )
    assert result.stdout.strip() == "", f"Yahoo references still found in: {result.stdout}"
