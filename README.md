# Outlook HTML Template Insertion Add-in

A Microsoft Outlook add-in that allows users to insert custom HTML content into email messages with a user-friendly interface.

## Features

- **HTML Content Insertion**: Paste HTML code and insert it directly into email message body
- **Modern UI**: Built with custom CSS for a clean, professional appearance
- **Sample Templates**: Pre-built HTML templates to get started quickly
- **Error Handling**: Comprehensive error messages and validation
- **Responsive Design**: Works well in the Outlook task pane

## Prerequisites

- Node.js (version 14 or later)
- Microsoft Outlook (desktop or web)
- Office 365 account or Office 2021+

## Installation

1. Clone or download this repository
2. Install dependencies:
   ```bash
   npm install
   ```

## Development

1. Start the development server:
   ```bash
   npm run dev-server
   ```

2. Start the add-in in Outlook:
   ```bash
   npm start
   ```

3. The add-in will open in Outlook. Look for the "Show Task Pane" button in the compose ribbon.

## Usage

1. **Open the Task Pane**: Click "Show Task Pane" in the Outlook compose ribbon
2. **Enter HTML Content**: Paste your HTML code into the textarea
3. **Insert Content**: Click "Insert HTML" to add the content to your email
4. **Use Sample Templates**: Click "Insert Sample HTML" to load a pre-formatted example

## How It Works

- The add-in works in **compose mode** only (new message, reply, or forward)
- HTML content replaces the current message body
- The interface provides real-time feedback and error handling
- Sample HTML templates help users get started quickly

## Supported HTML Features

- All standard HTML elements
- CSS styling (inline styles)
- Tables, lists, images, links
- Custom formatting and layouts

## Troubleshooting

- **Add-in not working**: Make sure you're in compose mode (new message, reply, or forward)
- **HTML not displaying correctly**: Verify your HTML is valid and properly formatted
- **Office.js errors**: Ensure you're using a supported version of Office

## Building for Production

```bash
npm run build
```

## Project Structure

```
src/
├── taskpane/
│   ├── components/
│   │   └── App.jsx          # Main application component
│   ├── index.jsx            # React entry point
│   └── taskpane.html        # HTML template
├── commands/
│   ├── commands.js          # Office.js command handlers
│   └── commands.html        # Commands HTML template
└── ...
```

## Technologies Used

- React 18
- Custom CSS (no external UI libraries)
- Office.js API
- Webpack
- Babel

## License

MIT License - see LICENSE file for details
