# Decisions for 0.2.0

Decisions made while building 0.2.0, with the reason for each.

1. References for new options are produced in Excel for Mac by reconfiguring an existing Excel-made pivot with AppleScript (field orientation, layout form, repeat labels, number format, captions), then saving in place. Excel for Mac cannot create a new pivot cache from AppleScript, and VBA cannot be imported, so every reference starts from an Excel-made pivot over the same source.
