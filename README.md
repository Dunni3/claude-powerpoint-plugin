# claude-powerpoint-plugin

A Claude Code plugin that enables creating and editing PowerPoint presentations using python-pptx.

## Install

```
/plugin install https://github.com/dunni3/claude-powerpoint-plugin
```

## Requirements

- Python with `python-pptx` installed (`pip install python-pptx`)

## Usage

Once installed, Claude will automatically use this skill when you ask it to create or edit PowerPoint presentations. For example:

- "Create a presentation about X"
- "Make a slide deck with these bullet points"
- "Edit this .pptx file and add a new slide"

## What it does

This plugin gives Claude structured knowledge about the python-pptx API so it can reliably create presentations with:

- Custom slide layouts and dimensions
- Text boxes with mixed formatting (fonts, colors, sizes)
- Shapes (rectangles, rounded rectangles, etc.)
- Images
- Helper functions for common patterns

## License

MIT
