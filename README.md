# Instructional Video Procedure Generator

A Python-based prototype that converts instructional videos into structured procedure documentation in **Bahasa Melayu**.

The application uses **TwelveLabs AI** to analyze uploaded videos and identify procedural steps, timestamps, descriptions, and tools. The extracted information is then automatically converted into downloadable **Microsoft Word** and **PowerPoint** files.

---

## Overview

Creating procedure documentation from instructional videos normally requires someone to manually:

- watch the entire video
- identify each important step
- record timestamps
- describe each action
- identify tools being used
- write the procedure document
- prepare presentation slides

This project was developed to automate much of that workflow.

Instead of manually analyzing the video, the application sends the uploaded video to an external AI video-analysis service. The AI generates structured procedural information, which is then processed by Python and converted into Word and PowerPoint documents.

The generated content is produced in **Bahasa Melayu**.

---

## Problem Statement

Instructional videos contain useful procedural information, but converting that information into written documentation can be repetitive and time-consuming.

For example, a person may need to repeatedly pause and replay a video to determine:

- what action is happening
- when the action begins
- when the action ends
- what tools are being used
- how the action should be described

The goal of this project is to reduce this manual effort by automatically analyzing instructional videos and generating structured procedure documentation.

---

## Main Features

- Upload instructional videos through a browser interface
- Support common video formats:
  - `.mp4`
  - `.mov`
  - `.avi`
  - `.mkv`
- Upload a PowerPoint `.pptx` template
- Analyze instructional videos using TwelveLabs
- Generate procedural steps in Bahasa Melayu
- Extract:
  - step number
  - step title
  - start timestamp
  - end timestamp
  - description
  - tools used
- Process AI responses as structured JSON
- Generate Microsoft Word procedure documents
- Generate PowerPoint presentation slides
- Allow users to define the output filename
- Display processing progress
- Display success and error messages
- Provide downloadable generated files
- Maintain generated file information using Streamlit session state

---

## How It Works

The overall workflow is:

```text
Instructional Video
        +
PowerPoint Template
        ↓
Streamlit Web Interface
        ↓
Upload Video
        ↓
TwelveLabs Video Indexing
        ↓
AI Video Analysis
        ↓
Structured JSON Response
        ↓
Procedure Step Processing
        ↓
Word Document Generation
        ↓
PowerPoint Generation
        ↓
Download Generated Files
```

---

## Processing Workflow

### 1. User Uploads the Files

The user provides:

- an instructional video
- a PowerPoint template
- an output filename

The application uses Streamlit to manage the upload process.

---

### 2. Temporary Video Storage

The uploaded video is temporarily saved so that it can be sent to the video-analysis service.

---

### 3. TwelveLabs Index Setup

The application attempts to create a video index named:

```text
video-proc-index
```

The configured model is:

```text
pegasus1.2
```

with video and audio processing options.

If creation of the index fails, the application attempts to locate an existing index with the same name.

---

### 4. Video Upload and Processing

The video is uploaded to TwelveLabs.

The application waits for the video to finish processing before requesting procedural information.

---

### 5. AI Procedure Extraction

The application sends instructions requesting the AI to identify the procedural steps shown in the video.

The expected information includes:

```text
Step Number
Step Title
Start Time
End Time
Description
Tools
```

The requested output language is **Bahasa Melayu**.

The AI response is expected to follow a structured JSON format so that Python can process it programmatically.

---

### 6. JSON Processing

The application reads the returned JSON and converts the extracted information into Python data structures.

Conceptually, a procedure step may contain information such as:

```json
{
  "step": 1,
  "title": "Buka penutup",
  "start_time": "00:05",
  "end_time": "00:12",
  "description": "Buka penutup peralatan dengan berhati-hati.",
  "tools": "Pemutar skru"
}
```

The actual output depends on the video and the AI response.

---

## Word Document Generation

The extracted procedure information is converted into a Microsoft Word `.docx` file using **python-docx**.

The document contains structured procedure information such as:

- procedure headings
- step numbers
- step titles
- timestamps
- descriptions
- tools

The Word file acts as one of the main generated outputs of the system.

---

## PowerPoint Generation

After generating the Word document, the application reads its content and converts the procedure information into PowerPoint slides.

The PowerPoint file is created using **python-pptx**.

The uploaded PowerPoint template is used as the basis for generating the presentation.

The generated slides mainly contain textual procedure information extracted from the Word document.

---

## Technologies Used

### Python

The main programming language used to implement:

- application logic
- file handling
- AI API integration
- JSON processing
- Word generation
- PowerPoint generation

---

### Streamlit

Used to build the browser-based user interface.

Streamlit provides:

- video upload controls
- PowerPoint template upload
- filename input
- processing buttons
- progress indicators
- status messages
- error messages
- download buttons

---

### TwelveLabs

Used as the external AI video-analysis service.

The application uses TwelveLabs to:

- upload instructional videos
- index video content
- analyze visual and audio information
- generate structured descriptions of procedural steps

The application does not train its own machine-learning model.

Instead, it integrates an external AI service into the document-generation workflow.

---

### TwelveLabs Python SDK

Provides the Python interface used to communicate with the TwelveLabs service.

It is used for operations such as:

- index management
- video upload
- processing status
- AI analysis requests

---

### HTTPX

Used as the HTTP client involved in communication with the external API.

---

### python-docx

Used to create and process Microsoft Word `.docx` files.

It handles:

- headings
- paragraphs
- procedure descriptions
- document structure

---

### python-pptx

Used to read PowerPoint templates and generate `.pptx` presentation files.

It handles:

- presentations
- slides
- text boxes
- slide layouts
- generated slide content

---

### JSON

Used as the structured format for receiving and processing the AI-generated procedure information.

---

### Dev Containers

The repository includes a development-container configuration using Python 3.11.

This provides a more consistent development environment and can be used with tools such as GitHub Codespaces.

---

## Input

The application requires the following inputs.

### Instructional Video

Supported extensions include:

```text
.mp4
.mov
.avi
.mkv
```

The application interface recommends using videos with a resolution of at least 360p.

However, video resolution is not currently validated automatically by the application.

---

### PowerPoint Template

The user provides a `.pptx` file that acts as the presentation template.

The application expects the template to contain at least one slide because its slide layout is reused during PowerPoint generation.

---

### Output Filename

The user can specify the name used for the generated files.

The default value is:

```text
procedure_document
```

---

### TwelveLabs API Key

The application requires a TwelveLabs API key.

The key is expected to be configured in Streamlit secrets as:

```text
TWELVE_API_KEY
```

The application also requires an internet connection because video analysis is performed through the external TwelveLabs service.

---

## Output

The application generates two main files.

### Word Document

```text
.docx
```

Contains:

- procedure steps
- timestamps
- descriptions
- tools
- headings

The content is generated in Bahasa Melayu.

---

### PowerPoint Presentation

```text
.pptx
```

Contains slide-based procedure information generated from the Word document.

The presentation uses the uploaded PowerPoint template as the basis for its layout.

---

## Repository Structure

```text
Instructional-Video-Procedure-Generator/
│
├── .devcontainer/
│   └── devcontainer.json
│
├── system.py
├── requirements.txt
└── README.md
```

---

### `system.py`

Contains the main application logic.

Responsibilities include:

- Streamlit interface
- file uploads
- API-key access
- TwelveLabs integration
- video indexing
- AI analysis requests
- JSON parsing
- Word document generation
- PowerPoint generation
- progress messages
- error handling
- download functionality

---

### `requirements.txt`

Contains the external Python dependencies required by the project.

The current repository does not pin specific dependency versions.

---

### `.devcontainer/devcontainer.json`

Defines the container-based development environment.

It includes configuration related to:

- Python 3.11
- editor extensions
- dependency installation
- application startup
- Streamlit port forwarding

---

## Example Workflow

A typical user workflow is:

```text
1. Open the Streamlit application
            ↓
2. Upload instructional video
            ↓
3. Upload PowerPoint template
            ↓
4. Enter output filename
            ↓
5. Click Start Processing
            ↓
6. Video uploaded to TwelveLabs
            ↓
7. AI analyzes video
            ↓
8. Procedure steps returned as JSON
            ↓
9. Word document generated
            ↓
10. PowerPoint presentation generated
            ↓
11. Download generated files
```

---

## Installation

Clone the repository:

```bash
git clone https://github.com/Scarlet-Rave/Instructional-Video-Procedure-Generator.git
```

Navigate to the project directory:

```bash
cd Instructional-Video-Procedure-Generator
```

Install the dependencies:

```bash
pip install -r requirements.txt
```

---

## API Configuration

The application requires a TwelveLabs API key.

When using Streamlit secrets, configure:

```toml
TWELVE_API_KEY = "your_api_key_here"
```

Do not commit real API keys to the GitHub repository.

---

## Running the Application

Run:

```bash
streamlit run system.py
```

Streamlit will provide a local URL that can be opened in a web browser.

---

## Usage

1. Start the Streamlit application.

2. Upload an instructional video.

3. Upload a PowerPoint template.

4. Enter the preferred output filename.

5. Click **Start Processing**.

6. Wait for the video to be uploaded and analyzed.

7. Review the processing status shown by the interface.

8. Download the generated Word document.

9. Download the generated PowerPoint presentation.

---

## Current Limitations

This repository represents a prototype and has several known limitations.

### External API Dependency

Video analysis depends on the TwelveLabs service.

The application therefore requires:

- a valid API key
- internet access
- a compatible TwelveLabs SDK
- access to a supported video-analysis model

Changes to the external API may require modifications to the application.

---

### AI Output Accuracy

The generated procedure steps are created by an AI system.

The application does not currently perform detailed validation of:

- whether every detected action is correct
- timestamp accuracy
- missing procedural steps
- incorrect tools
- hallucinated information
- JSON field types
- procedural completeness

Human review is therefore recommended before using generated procedures.

---

### PowerPoint Template Handling

Template support is relatively basic.

The application does not currently perform advanced template-aware formatting such as:

- intelligent text placement
- automatic font matching
- automatic color matching
- dynamic text resizing
- automatic overflow handling
- multiple slide-layout selection
- advanced company branding

---

### PowerPoint Slide Generation

The current document-to-slide conversion may incorrectly interpret headings beginning with:

```text
Langkah
```

as procedure steps.

This can potentially create an unwanted introductory slide.

---

### Empty Templates

The application expects the uploaded PowerPoint template to contain at least one slide.

A completely empty presentation cannot provide a first-slide layout and may cause the process to fail.

---

### Security

The current HTTP configuration disables TLS certificate verification using:

```text
verify=False
```

This weakens HTTPS certificate validation and should be corrected before using the application in a production environment.

---

### Temporary File Handling

Temporary files are created during processing but are not fully managed or explicitly deleted afterward.

Uploaded videos stored by the external video-analysis service are also not automatically removed by the current implementation.

---

### Error Recovery

The application currently does not provide:

- processing cancellation
- automatic retry
- workflow resume
- intermediate-result recovery
- manual correction interface

If a major error occurs, processing may need to be restarted.

---

### No Editing Interface

Users cannot currently review and modify detected procedure steps before the Word and PowerPoint files are generated.

A future version could add an editing stage such as:

```text
AI Analysis
     ↓
Procedure Preview
     ↓
User Corrections
     ↓
Document Generation
```

---

### Limited Testing

The repository currently does not contain:

- automated unit tests
- integration tests
- sample videos
- sample templates
- API compatibility tests

---

## Future Improvements

Possible improvements include:

- procedure preview before export
- user editing of detected steps
- stronger JSON validation
- automatic timestamp validation
- automatic tool verification
- better API error handling
- retry functionality
- temporary-file cleanup
- secure HTTPS verification
- dependency version pinning
- automated tests
- multiple PowerPoint layouts
- better text positioning
- automatic font and color matching
- long-text handling
- screenshot extraction from videos
- procedure screenshots inside Word documents
- procedure screenshots inside presentation slides
- bilingual procedure generation
- structured procedure database storage
- improved video-analysis models
- local AI model support
- removal of processed videos from external storage

---

## Technical Skills Demonstrated

This project demonstrates experience with:

- Python application development
- Streamlit interface development
- REST/API-based AI integration
- video-analysis workflows
- prompt design
- structured AI output
- JSON processing
- document automation
- Microsoft Word generation
- PowerPoint generation
- file upload handling
- temporary-file management
- session state
- error handling
- container-based development environments
- multilingual AI applications

---

## Project Scope

The project should be considered an **AI-assisted application prototype** rather than a custom machine-learning model.

The video-understanding capability is provided by TwelveLabs.

The main technical contribution of the application is the integration of:

```text
Video Upload
      +
AI Video Analysis
      +
Structured Procedure Extraction
      +
Word Automation
      +
PowerPoint Automation
```

into a single workflow.

---

## Disclaimer

The generated procedures should be reviewed by a human before being used as official operational instructions.

AI-generated descriptions and timestamps may contain errors or incomplete information.

Any confidential, proprietary, or internal company information should not be included in the public repository.
