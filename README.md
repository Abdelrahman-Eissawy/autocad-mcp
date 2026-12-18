# AutoCAD MCP

An MCP server that lets Claude draw in a running AutoCAD. You give Claude a sketch or a description, and it draws the floor plan: walls, doors, windows, dimensions, room tags and a title block sheet, then audits its own drawing.

It talks to AutoCAD through the COM API, so it works on Windows with full AutoCAD (not AutoCAD LT).

## What you need

- Windows 10 or 11
- Full AutoCAD (built and tested on AutoCAD 2025)
- [Claude Desktop](https://claude.ai/download)

## Install

**Option 1: one command.** Open PowerShell and paste:

```powershell
powershell -ExecutionPolicy ByPass -c "irm https://raw.githubusercontent.com/Abdelrahman-Eissawy/autocad-mcp/main/install.ps1 | iex"
```

**Option 2: double-click.** Click **Code > Download ZIP** on this page, unzip it, and double-click `install.bat`.

Both do the same thing:

1. Install [uv](https://docs.astral.sh/uv/) if you don't have it (it sets up Python for you).
2. Copy the server to `C:\Users\<you>\mcp-servers\autocad-mcp`.
3. Install the Python packages (`mcp`, `pywin32`, `shapely`).
4. Add the server to Claude Desktop's `claude_desktop_config.json`. Your old config is backed up next to it first.

Then quit Claude Desktop fully (right-click its icon near the clock and choose Quit), open it again, and open AutoCAD.

## Try it

Attach a photo of a hand sketch with dimensions and ask:

> Draw this floor plan in AutoCAD. Use the autocad tools, audit the drawing until it's clean, then make the title block sheet.

Claude follows the same order every time: `setup_drawing`, `draw_wall`, `merge_walls`, `place_door`, `place_window`, `draw_outline`, `add_dimension_chain`, `add_room_tag`, `audit_drawing`, `add_title_block`, `check_drawing`, `save_drawing`.

## Tools

| Tool | What it does |
|---|---|
| `setup_drawing` | New drawing with AIA layers, text style and dimension style |
| `draw_wall` | A wall on its centreline, with openings and grey poche |
| `merge_walls` | Joins wall pieces so corners are clean |
| `place_door` | Door leaf and swing |
| `place_window` | Window in a wall |
| `draw_outline` | Polyline for porches, steps and floor edges |
| `add_dimension_chain` | A chain of dimensions, horizontal or vertical |
| `add_room_tag` | Room name and size |
| `audit_drawing` | Finds double lines, duplicates, overlapping text and loose wall lines |
| `add_title_block` | Paper-space sheet A-101 with a title block at 1/4" = 1'-0" |
| `check_drawing` | Lists every dimension so you can compare with the sketch |
| `save_drawing` | Saves the DWG |

## Good to know

- Drawing units are inches, shown as feet and inches. Layers follow the AIA / US National CAD Standard names (`A-WALL`, `A-DOOR`, `A-GLAZ`, `A-ANNO-DIMS` and so on). Change `LAYERS` and `SCALE` at the top of `server.py` to match your office standard.
- The server only draws in the drawing it created. It never touches your other open drawings.
- It connects to whichever full AutoCAD is registered on your PC. To pin a release, set the `AUTOCAD_PROGID` environment variable, for example `AutoCAD.Application.25` for AutoCAD 2025.
- Check every dimension before anything leaves your desk. You sign the drawing, not the AI.

## Uninstall

Remove the `"autocad"` entry from `claude_desktop_config.json` (Claude Desktop: Settings > Developer > Edit Config) and delete `C:\Users\<you>\mcp-servers\autocad-mcp`.

## License

MIT
