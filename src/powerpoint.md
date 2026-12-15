Generate a PowerPoint presentation using a Python script. Returns a markdown hyperlink for downloading the generated file.

Set `output_format` to `original` for PPTX (default), `pdf` for PDF only or `both` for both files. Always write a PPTX to the buffer. The server converts it and returns the requested links. Preserve all links.

Template structure:
```python
# Allowed packages
import numpy as np
from pptx import Presentation

# Import here other pptx packages you need, but do not import other packages that are not allowed.

# Buffer to save the PowerPoint file, previously defined in the server.py file
PPTX_BUFFER = pptx_buffer # Do not modify this line, it is defined in the server.py file

# Initialize a new Presentation instance
prs = Presentation() # slides ratio has to be 16:9 not 4:3

# Generate here the necessary transformations for generating the PowerPoint presentation according to the user's request. Use titles, subtitles, diagrams, tables, colors, clear fonts, and other elements to make the presentation visually appealing and easy to understand.

# Save the presentation
prs.save(PPTX_BUFFER) # Do not modify this line, it is defined in the server.py file
```

Provide a complete Python script following this template to generate your PowerPoint presentation.

This tool return a markdown hyperlink for download: `[Download {filename}.{ext}](/api/v1/files/{id}/content)`. The path must be immutable; only {id} is dynamic. If the assistant modifies this output, users cannot download generated or reviewed files.
