# Outlook Email Drafts

A lightweight Windows application that lets users create Outlook email drafts directly from a browser, with optional attachments and support for multiple recipients. The project uses a small Express backend to accept form input and generate temporary Visual Basic Script (VBS) automation files that open draft emails in Outlook.

## Overview

This project was designed to simplify the process of creating email drafts in Microsoft Outlook without manually opening a new message for each recipient. It is especially useful for repeated communications such as sending a standardized message to multiple contacts, while optionally attaching a file.

## Tech Stack

- Node.js
- Express.js
- JavaScript (frontend and backend)
- HTML5 and CSS3
- Windows Script Host (WSH)
- Microsoft Outlook COM automation

## Features

- Multi-recipient email drafting
- Subject and message customization
- Optional file attachments
- Temporary file handling for Outlook automation
- Cross-origin API support for browser requests
- Simple front-end form interface
- Windows-based Outlook integration

## Architecture

The application is split into a small front-end and a backend service:

- `index.html` provides the user interface
- `app.js` handles client-side validation and request submission
- `server.js` exposes the API, validates incoming data, and generates Outlook automation scripts
- Temporary files are created in a local Windows folder and cleaned up after use

## Requirements

- Windows operating system
- Microsoft Outlook installed and configured
- Node.js 18 or newer
- npm

## Installation

```bash
npm install
```

## Run the Application

Start the server:

```bash
npm start
```

For development with automatic restarts:

```bash
npm run dev
```

Then open the app in your browser at:

```text
http://localhost:3000/
```

## Usage

1. Open the web application.
2. Enter one or more recipient email addresses separated by commas.
3. Add a subject and message body.
4. Optionally attach a file.
5. Submit the form.
6. Outlook opens new draft emails for the provided recipients.

## Notes

- This project depends on Outlook being available on the machine running the app.
- The application uses temporary VBS scripts and temporary files for automation.
- It is intended for local Windows usage rather than cloud deployment.

## License

This project is provided as-is for educational and internal use.
