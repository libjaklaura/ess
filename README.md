# Game Jam Repository Analysis

This repository contains the Python scripts and datasets used in my study of development patterns in game jam projects. The study analyzes 104 publicly available GitHub repositories.

## Research questions

- RQ1: How does development activity change throughout a game jam?
- RQ2: How is development work distributed among team members?
- RQ3: How does team size affect development activity during a game jam?
- RQ4: How do development patterns differ between game engines used in game jam projects?

## Repository structure

- `collect_game_jams.py` - collects and filters repositories using the GitHub API.
- `analyze_game_jams_final.py` - analyzes commit histories, contributor activity, file modifications and project size.
- `data/` - selected repositories, raw commits and file-level data.
- `results/` - selected CSV results for the four research questions.

## Usage

Python 3.10 or newer is required. Install the necessary libraries:

```bash
pip install requests numpy scipy pandas statsmodels
```

To collect candidate repositories:

```bash
python collect_game_jams.py
```

The game jam dates were manually verified before the final repository selection. The selected repositories are listed in `data/game_jam_repositories.xlsx`.

To analyze the selected repositories:

```bash
python analyze_game_jams_final.py --input data/game_jam_repositories.xlsx --output analysis_results
```

Use `--code-changes` for file-level analysis and `--project-size` for project snapshot analysis. The snapshot analysis also requires Git. Set the `GITHUB_TOKEN` environment variable for authenticated GitHub API requests, particularly when collecting file-level data.

## Data and results

The included CSV files contain the results obtained during the study, so downloading the repository histories again is not necessary to inspect the results. The commit analysis covers 104 repositories, the file-level analysis covers 101 repositories, and the project snapshot analysis covers 100 repositories.
