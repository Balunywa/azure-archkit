# Azure drawing conventions

For Azure architecture diagrams in this repository, use the `archkit` Python
package and `examples/azure_web_app.py` as the starting point. Preserve the
13.333 x 7.5 inch frame, Segoe UI typography, Azure blue, container semantics,
orthogonal flows, generated legends and speaker notes.

Use official Azure architecture PNGs supplied by the user; never invent service
logos or treat placeholder squares as real icons. Keep generated decks under
`output/` and do not commit them. Explain numbered steps in notes. Correct layout
diagnostics and review crossing advisories before considering a diagram ready.
Do not imply a resource group is a network boundary or an example is deployed
infrastructure. Split dense drawings instead of shrinking text below 8 pt.
