# Video Procedure Automation V1

**This application converts instructional videos into written procedures in Malay, as Word and PowerPoint files.**

Upload a video and a PowerPoint template. TwelveLabs, an online AI service, analyses the video and lists each step with its time, description and tools. The application then creates both files for you to download.

This is the first of three versions. [V2](https://github.com/Scarlet-Rave/Video-Procedure-Automation-V2) added English, and [V3](https://github.com/Scarlet-Rave/Video-Procedure-Automation-V3) added a dashboard.

## Screenshot

The screenshot uses sample data instead of real AI results. This repository provides the source code only. The application is not hosted for public use.

![The V1 application after processing a sample video](docs/screenshots/app.png)

## Getting started

**Requirements:** Python and a [TwelveLabs](https://www.twelvelabs.io/) API key.

1. Download the project and install the required packages:

   ```bash
   git clone https://github.com/Scarlet-Rave/Video-Procedure-Automation-V1.git
   cd Video-Procedure-Automation-V1
   pip install -r requirements.txt
   ```

2. Create a file called `.streamlit/secrets.toml` and add your API key. Do not upload this file to GitHub.

   ```toml
   TWELVE_API_KEY = "your_api_key_here"
   ```

3. Start the application:

   ```bash
   streamlit run app.py
   ```

## Important notes

- Videos are sent to TwelveLabs for processing. Only use videos that you have permission to share.
- Each video can be up to 200 MB and 1 hour long, with a resolution of at least 360p.
- The AI may miss steps or describe them incorrectly. Review the result before you use it.
- The template must contain at least one slide.
- The PowerPoint file may begin with one extra slide, which you can delete.
- This version is for testing only. It does not verify the security certificate (`verify=False`) when it connects to TwelveLabs.

## Project structure

All of the code is in `app.py`:

| Section | File Location |
| --- | --- |
| Page text and upload fields | The top of the file |
| Instructions given to the AI | `ask_for_steps_json` |
| Word file | `write_docx` |
| PowerPoint file | `docx_to_pptx` and `add_slide` |

**Built with:** Python, Streamlit, TwelveLabs, python-docx and python-pptx.
