# Excel Story to MP3: AI Audio Automation

![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?logo=python&logoColor=white)
![n8n](https://img.shields.io/badge/Automation-n8n-EA4B71)
![Gemini](https://img.shields.io/badge/Translation-Google%20Gemini-4285F4)
![ElevenLabs](https://img.shields.io/badge/Voice%20%26%20SFX-ElevenLabs-000000)

Drop an Excel file with a story into a folder and get back a finished **MP3 with narration, sound effects and a timestamp sheet**, in the language of your choice. The whole process runs automatically in n8n.

----

## Overview

Writing a script is only half of producing an audio story. Translating it, recording the voice, finding sound effects and lining everything up on a timeline normally takes hours. This project automates all of it:

1. You write the story in a simple Excel sheet.
2. **Google Gemini** translates the narration into the target language.
3. **ElevenLabs** generates the voice for each scene and the sound effects.
4. A **Python mixer** places every clip on a timeline, records the timestamps, and exports the final MP3.

Target output: a roughly **2-minute story** as an MP3, plus timestamps and subtitles.

## How it works

```mermaid
flowchart LR
    A[Excel file dropped<br/>in input folder] --> B[n8n reads<br/>story rows]
    B --> C[Gemini translates<br/>narration]
    C --> D[ElevenLabs<br/>voice per scene]
    D --> E[ElevenLabs<br/>sound effects]
    E --> F[Python mixer<br/>timeline + timestamps]
    F --> G[Output folder<br/>MP3 + timeline + SRT]
```

## Features

- **Folder-triggered**: start the pipeline by dropping an `.xlsx` file into a watched folder.
- **Multi-language**: change one setting to produce the story in another language.
- **Voice and sound effects**: narration and sound effects are generated per scene.
- **Timing control**: sound effects can play under the narration (`with`), before it (`before`) or right after it (`after`), with a configurable pause between scenes.
- **Timestamps included**: every narration line and sound effect gets a start and end time.
- **Subtitles**: an `.srt` file is created from the narration timing.
- **Credit-friendly**: generated audio is cached, and a built-in estimator shows the ElevenLabs credits a story will use.

## Tech stack

| Part | Tool |
|---|---|
| Workflow automation | [n8n](https://n8n.io) (self-hosted) |
| Translation | Google Gemini API |
| Voice and sound effects | ElevenLabs API |
| Audio mixing | Python, `pydub`, `ffmpeg` |
| Story input | Excel (`openpyxl`) |

## Project structure

```
.
├── README.md
├── requirements.txt
├── story_template.xlsx             # sample 2-minute story
├── story_to_audio.py               # timeline and mixing logic, plus optional standalone CLI
├── mix_audio.py                    # mixer called by the n8n workflow
└── workflows/
    └── n8n_workflow_story_pipeline.json   # import this into n8n
```

## Prerequisites

- **Python 3.9+**, with "Add Python to PATH" ticked during install
- **ffmpeg** (for example `winget install Gyan.FFmpeg` on Windows)
- **Node.js 20.19 to 24.x** and **n8n** (`npm install n8n -g`)
- A **Gemini API key** from [Google AI Studio](https://aistudio.google.com/apikey)
- An **ElevenLabs API key** and a **Voice ID** ([elevenlabs.io](https://elevenlabs.io); the free plan works)

## Installation

**1. Clone the repository**

```bash
git clone https://github.com/sanjay7337429/story-to-mp3-n8n.git
cd story-to-mp3-n8n
```

**2. Install the Python packages**

```bash
python -m pip install -r requirements.txt
```

**3. Create the working folders** (the workflow expects these paths; edit them in the **Config** node if you use others)

```
C:\n8n_story\input     # drop Excel files here
C:\n8n_story\output    # finished MP3 files appear here
C:\n8n_story\work      # temporary audio files
C:\n8n_story\project   # copy mix_audio.py, story_to_audio.py and requirements.txt here
```

**4. Start n8n**

n8n 2.x turns off the two nodes this project needs (Local File Trigger and Execute Command), so start it like this.

PowerShell:

```powershell
$env:NODES_EXCLUDE="[]"
n8n
```

Then open <http://localhost:5678>.

**5. Import the workflow**

In n8n choose **Create workflow**, open the **⋯** menu, select **Import from file**, and pick `workflows/n8n_workflow_story_pipeline.json`.

## Configuration

### Credentials

Create two **Header Auth** credentials in n8n. Your keys stay inside n8n and are never saved in the exported workflow.

| Credential | Header name | Header value | Used by |
|---|---|---|---|
| Gemini | `x-goog-api-key` | your Gemini key | Translation node |
| ElevenLabs | `xi-api-key` | your ElevenLabs key | Voice and SFX nodes |

### Config node

| Field | Example | Meaning |
|---|---|---|
| `language` | `Hindi` | Target language (`English` keeps the original text) |
| `voiceId` | your ElevenLabs voice ID | Narrator voice |
| `workDir` | `C:/n8n_story/work` | Temporary audio files |
| `outputDir` | `C:/n8n_story/output` | Final files |
| `projectDir` | `C:/n8n_story/project` | Folder containing the Python scripts |

## Excel format

Use a sheet named `Story` with one row per scene.

| Column | Required | Description |
|---|---|---|
| `Scene` | Yes | Scene number |
| `Narration (English)` or `Text (English)` | Yes | The narration for that scene |
| `SFX prompt (English)` | No | Describes the sound effect, for example "Ocean waves crashing on rocks" |
| `SFX seconds` | No | Length of the sound effect (about 3 to 10 seconds works well) |
| `SFX mode` | No | `with` (default), `before` or `after` |
| `Pause after (s)` | No | Silence after the scene (default 1 second) |

## Usage

1. Make sure n8n is running, then click **Execute workflow** to test, or publish the workflow to keep it listening.
2. Copy your Excel file into the **input** folder.
3. Wait a few minutes while the workflow runs.
4. Collect the results from the **output** folder.

### Output files

| File | Contents |
|---|---|
| `<name>_<language>.mp3` | Final mixed audio |
| `<name>_<language>_timeline.xlsx` | Start and end time of every narration line and sound effect |
| `<name>_<language>.srt` | Subtitles for the narration |

## Credits and costs (ElevenLabs free plan)

The free plan includes about 10,000 credits per month. As a rough guide:

- Voice: 1 credit per character (about half with the Flash model).
- Sound effects: about 40 credits per second of audio.
- The sample story uses roughly 2,800 credits on the Flash model.

Check any story before running it:

```bash
python story_to_audio.py --excel story_template.xlsx --estimate
```

## Optional: standalone command line mode

`story_to_audio.py` can also run the full pipeline without n8n. In this mode, translation uses the Anthropic Claude API, so you need `ANTHROPIC_API_KEY` and `ELEVENLABS_API_KEY` set as environment variables or in a `.env` file.

```bash
python story_to_audio.py --excel story_template.xlsx --lang English Hindi
```

## Troubleshooting

| Problem | Likely cause and fix |
|---|---|
| A node shows a "?" icon in n8n | Start n8n with `NODES_EXCLUDE="[]"` (see Installation, step 4) |
| Workflow seems stuck on the first node | It is waiting for a file. Add the Excel file after starting the run |
| Translation node returns 403 or 401 | Check the credential header name `x-goog-api-key` and the key value |
| Translation node returns 404 | The Gemini model name changed. Update `geminiModel` or the URL |
| `python` not recognized in the Python Mixer step | Restart n8n from a new terminal opened after installing Python |
| ElevenLabs error about the voice | Use a default voice; some library voices are not available on the free plan |
| MP3 length differs from the 2-minute target | Adjust narration length or the `Pause after (s)` column and run again |

## Security

- Never commit API keys. They belong in n8n credentials or a local `.env` file, which `.gitignore` excludes.
- Before publishing a workflow export, search the file for key fragments such as `AIza`, `AQ.` and `sk_`.

## Roadmap

- Background music track with automatic volume ducking
- Multiple narrator voices per story
- Upload finished audio to cloud storage
- Notification when a story finishes
