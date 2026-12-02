# Default PPT Style & Workflow (ZGCA Slides)

Whenever the user asks to create, redesign, visualize, or polish a PPT / slide deck / presentation / single slide (whether from text, outline, or reference screenshots), **default to using the `zgca-slides` skill** unless the user explicitly requests a different template or visual style.

Follow these non-negotiable defaults:

1. **Read `zgca-slides` first**: Load the `zgca-slides` `SKILL.md` (and relevant files in `references/`) before designing or coding slides. Do not skip it when the user uploads screenshots.
2. **Blue-anchored academic aesthetic**: Use a pure white `#FFFFFF` slide canvas, the signature top-left blue hexagon + bold `#0134AA` title header, deep royal blue `#0B3AA6` banners, soft blue `#EDF2FC` highlights, and deep navy `#13233A` bottom takeaway bars. Reserve orange (`#B04C17`) and green (`#5B8A3C`) strictly for restrained multi-track semantic contrast; avoid high-saturation blue-purple gradients and rainbow palettes.
3. **Verbatim text protection**: When the user provides text or an outline to visualize, preserve every required point faithfully—never silently drop text or fabricate unsupported data.
4. **Use the bundled toolchain**: Build `.pptx` files with `scripts/zgca_kit.py` (which handles cross-platform CJK `<a:ea>` font injection automatically) and always run `scripts/render_qa.sh` followed by visual inspection (`read_file` on the rendered PNGs) before delivering the final file.
