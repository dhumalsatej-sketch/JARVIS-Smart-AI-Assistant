# JARVIS – Smart AI Voice Assistant

JARVIS is a Python-based AI voice assistant designed to provide intelligent responses and automate everyday desktop tasks through voice commands.

## Features

- AI-powered conversational responses
- Continuous voice listening
- Speech recognition and text-to-speech interaction
- Desktop application and website launching
- Windows system automation
- System resource monitoring
- Screen brightness control
- Clipboard operations
- Camera and image processing
- Wikipedia search
- Timer, stopwatch, and reminder functionality
- Voice typing
- Graphical HUD interface
- Live sentence streaming for AI responses

## Technology Stack

- **Language:** Python
- **AI Integration:** OpenAI-compatible API / Ollama
- **GUI:** PyQt5
- **Speech Recognition:** SpeechRecognition
- **Computer Vision:** OpenCV, NumPy
- **System Automation:** PyAutoGUI, PyWin32, Pywinauto
- **Database:** SQLite
- **System Monitoring:** psutil

## Project Structure

```text
JARVIS/
├── jarvis.py
├── jarvis_gui.py
├── proactive_intelligence.py
├── jarvis_hud_background.png
├── search_icon_template.png
├── requirements.txt
├── README.md
└── .gitignore
```

## Installation

1. Clone the repository:

```bash
git clone git clone https://github.com/dhumalsatej-sketch/JARVIS-Smart-AI-Assistant.git
```

2. Open the project directory:

```bash
cd JARVIS-Smart-AI-Assistant
```

3. Create a virtual environment:

```bash
python -m venv .venv
```

4. Activate it on Windows:

```bash
.venv\Scripts\activate
```

5. Install dependencies:

```bash
pip install -r requirements.txt
```

## Running JARVIS

```bash
python jarvis.py
```

## Requirements

- Windows operating system
- Python 3.11
- Working microphone
- Internet connection for online services
- Ollama or a configured AI API
- Required API credentials where applicable

## Security

- Do not upload API keys, passwords, personal databases, or private recordings.
- Keep credentials in local environment variables or private configuration files.
- Personal runtime data is excluded through `.gitignore`.

## License

See [LICENSE.txt](LICENSE.txt).

---

**JARVIS – Your Personal AI Desktop Assistant**