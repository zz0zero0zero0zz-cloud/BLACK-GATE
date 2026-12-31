/* writer.js — Word (.docx) writer for البوابة السوداء.
   Loaded only when the writer studio exports, so the reader page stays light.
   The document is A4, the page is painted dark with a single-column table cell
   (viewers that ignore <w:background> still show black), and Amiri is embedded
   as a subset in the ECMA-376 obfuscated .odttf form so the text looks the same
   on a phone that has never installed the font. */
(function (root) {
  "use strict";

  var FONT_NAME = "Amiri";
  var FONT_KEY = "{B1A6C0DE-2F4E-4A11-9C3D-7E5F0A1B2C3D}";
  var FONT_PATH = "word/fonts/font1.odttf";
  var PARTS = {
"[Content_Types].xml": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPFR5cGVzIHhtbG5zPSJodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvcGFja2FnZS8yMDA2L2NvbnRlbnQtdHlwZXMiPjxEZWZhdWx0IEV4dGVuc2lvbj0icmVscyIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1wYWNrYWdlLnJlbGF0aW9uc2hpcHMreG1sIiAvPjxEZWZhdWx0IEV4dGVuc2lvbj0ieG1sIiBDb250ZW50VHlwZT0iYXBwbGljYXRpb24veG1sIiAvPjxEZWZhdWx0IEV4dGVuc2lvbj0ib2R0dGYiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi92bmQub3BlbnhtbGZvcm1hdHMtb2ZmaWNlZG9jdW1lbnQub2JmdXNjYXRlZEZvbnQiIC8+PE92ZXJyaWRlIFBhcnROYW1lPSIvd29yZC9kb2N1bWVudC54bWwiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi92bmQub3BlbnhtbGZvcm1hdHMtb2ZmaWNlZG9jdW1lbnQud29yZHByb2Nlc3NpbmdtbC5kb2N1bWVudC5tYWluK3htbCIgLz48T3ZlcnJpZGUgUGFydE5hbWU9Ii93b3JkL3N0eWxlcy54bWwiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi92bmQub3BlbnhtbGZvcm1hdHMtb2ZmaWNlZG9jdW1lbnQud29yZHByb2Nlc3NpbmdtbC5zdHlsZXMreG1sIiAvPjxPdmVycmlkZSBQYXJ0TmFtZT0iL3dvcmQvc2V0dGluZ3MueG1sIiBDb250ZW50VHlwZT0iYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3JtYXRzLW9mZmljZWRvY3VtZW50LndvcmRwcm9jZXNzaW5nbWwuc2V0dGluZ3MreG1sIiAvPjxPdmVycmlkZSBQYXJ0TmFtZT0iL3dvcmQvZm9udFRhYmxlLnhtbCIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1vZmZpY2Vkb2N1bWVudC53b3JkcHJvY2Vzc2luZ21sLmZvbnRUYWJsZSt4bWwiIC8+PE92ZXJyaWRlIFBhcnROYW1lPSIvd29yZC90aGVtZS90aGVtZTEueG1sIiBDb250ZW50VHlwZT0iYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3JtYXRzLW9mZmljZWRvY3VtZW50LnRoZW1lK3htbCIgLz48T3ZlcnJpZGUgUGFydE5hbWU9Ii9kb2NQcm9wcy9jb3JlLnhtbCIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1wYWNrYWdlLmNvcmUtcHJvcGVydGllcyt4bWwiIC8+PE92ZXJyaWRlIFBhcnROYW1lPSIvZG9jUHJvcHMvYXBwLnhtbCIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1vZmZpY2Vkb2N1bWVudC5leHRlbmRlZC1wcm9wZXJ0aWVzK3htbCIgLz48L1R5cGVzPg==",
"_rels/.rels": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPFJlbGF0aW9uc2hpcHMgeG1sbnM9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9wYWNrYWdlLzIwMDYvcmVsYXRpb25zaGlwcyI+PFJlbGF0aW9uc2hpcCBJZD0icklkMyIgVHlwZT0iaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURvY3VtZW50LzIwMDYvcmVsYXRpb25zaGlwcy9leHRlbmRlZC1wcm9wZXJ0aWVzIiBUYXJnZXQ9ImRvY1Byb3BzL2FwcC54bWwiIC8+PFJlbGF0aW9uc2hpcCBJZD0icklkMiIgVHlwZT0iaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL3BhY2thZ2UvMjAwNi9yZWxhdGlvbnNoaXBzL21ldGFkYXRhL2NvcmUtcHJvcGVydGllcyIgVGFyZ2V0PSJkb2NQcm9wcy9jb3JlLnhtbCIgLz48UmVsYXRpb25zaGlwIElkPSJySWQxIiBUeXBlPSJodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzL29mZmljZURvY3VtZW50IiBUYXJnZXQ9IndvcmQvZG9jdW1lbnQueG1sIiAvPjwvUmVsYXRpb25zaGlwcz4=",
"docProps/core.xml": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPGNwOmNvcmVQcm9wZXJ0aWVzIHhtbG5zOmNwPSJodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvcGFja2FnZS8yMDA2L21ldGFkYXRhL2NvcmUtcHJvcGVydGllcyIgeG1sbnM6ZGM9Imh0dHA6Ly9wdXJsLm9yZy9kYy9lbGVtZW50cy8xLjEvIiB4bWxuczpkY3Rlcm1zPSJodHRwOi8vcHVybC5vcmcvZGMvdGVybXMvIiB4bWxuczpkY21pdHlwZT0iaHR0cDovL3B1cmwub3JnL2RjL2RjbWl0eXBlLyIgeG1sbnM6eHNpPSJodHRwOi8vd3d3LnczLm9yZy8yMDAxL1hNTFNjaGVtYS1pbnN0YW5jZSI+PGRjOnRpdGxlPjwvZGM6dGl0bGU+PGRjOnN1YmplY3Q+PC9kYzpzdWJqZWN0PjxkYzpjcmVhdG9yPjwvZGM6Y3JlYXRvcj48Y3A6a2V5d29yZHM+PC9jcDprZXl3b3Jkcz48Y3A6bGFzdE1vZGlmaWVkQnk+2LnYqNiv2KfZhNmE2Ycg2YXYp9is2K8g2KfZhNi12YjYp9mBPC9jcDpsYXN0TW9kaWZpZWRCeT48Y3A6cmV2aXNpb24+NTc8L2NwOnJldmlzaW9uPjxkY3Rlcm1zOmNyZWF0ZWQgeHNpOnR5cGU9ImRjdGVybXM6VzNDRFRGIj4yMDI2LTEyLTEwVDE4OjQ0OjAwWjwvZGN0ZXJtczpjcmVhdGVkPjxkY3Rlcm1zOm1vZGlmaWVkIHhzaTp0eXBlPSJkY3Rlcm1zOlczQ0RURiI+MjAyNi0xMi0xMVQwNToyOTowMFo8L2RjdGVybXM6bW9kaWZpZWQ+PC9jcDpjb3JlUHJvcGVydGllcz4=",
"docProps/app.xml": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPFByb3BlcnRpZXMgeG1sbnM9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2L2V4dGVuZGVkLXByb3BlcnRpZXMiIHhtbG5zOnZ0PSJodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9kb2NQcm9wc1ZUeXBlcyI+PFRlbXBsYXRlPk5vcm1hbDwvVGVtcGxhdGU+PFRvdGFsVGltZT43NjwvVG90YWxUaW1lPjxQYWdlcz4zNTwvUGFnZXM+PFdvcmRzPjIwMjA4PC9Xb3Jkcz48Q2hhcmFjdGVycz4xMTUxOTA8L0NoYXJhY3RlcnM+PEFwcGxpY2F0aW9uPk1pY3Jvc29mdCBPZmZpY2UgV29yZDwvQXBwbGljYXRpb24+PERvY1NlY3VyaXR5PjA8L0RvY1NlY3VyaXR5PjxMaW5lcz45NTk8L0xpbmVzPjxQYXJhZ3JhcGhzPjI3MDwvUGFyYWdyYXBocz48U2NhbGVDcm9wPmZhbHNlPC9TY2FsZUNyb3A+PENvbXBhbnk+PC9Db21wYW55PjxMaW5rc1VwVG9EYXRlPmZhbHNlPC9MaW5rc1VwVG9EYXRlPjxDaGFyYWN0ZXJzV2l0aFNwYWNlcz4xMzUxMjg8L0NoYXJhY3RlcnNXaXRoU3BhY2VzPjxTaGFyZWREb2M+ZmFsc2U8L1NoYXJlZERvYz48SHlwZXJsaW5rc0NoYW5nZWQ+ZmFsc2U8L0h5cGVybGlua3NDaGFuZ2VkPjxBcHBWZXJzaW9uPjE2LjAwMDA8L0FwcFZlcnNpb24+PC9Qcm9wZXJ0aWVzPg==",
"word/_rels/document.xml.rels": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPFJlbGF0aW9uc2hpcHMgeG1sbnM9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9wYWNrYWdlLzIwMDYvcmVsYXRpb25zaGlwcyI+PFJlbGF0aW9uc2hpcCBJZD0icklkMyIgVHlwZT0iaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURvY3VtZW50LzIwMDYvcmVsYXRpb25zaGlwcy9zZXR0aW5ncyIgVGFyZ2V0PSJzZXR0aW5ncy54bWwiIC8+PFJlbGF0aW9uc2hpcCBJZD0icklkMiIgVHlwZT0iaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURvY3VtZW50LzIwMDYvcmVsYXRpb25zaGlwcy9zdHlsZXMiIFRhcmdldD0ic3R5bGVzLnhtbCIgLz48UmVsYXRpb25zaGlwIElkPSJySWQ2IiBUeXBlPSJodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzL3RoZW1lIiBUYXJnZXQ9InRoZW1lL3RoZW1lMS54bWwiIC8+PFJlbGF0aW9uc2hpcCBJZD0icklkNSIgVHlwZT0iaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURvY3VtZW50LzIwMDYvcmVsYXRpb25zaGlwcy9mb250VGFibGUiIFRhcmdldD0iZm9udFRhYmxlLnhtbCIgLz48L1JlbGF0aW9uc2hpcHM+",
"word/theme/theme1.xml": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPGE6dGhlbWUgeG1sbnM6YT0iaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2L21haW4iIG5hbWU9ItmG2LPZgiBPZmZpY2UiPjxhOnRoZW1lRWxlbWVudHM+PGE6Y2xyU2NoZW1lIG5hbWU9Ik9mZmljZSI+PGE6ZGsxPjxhOnN5c0NsciB2YWw9IndpbmRvd1RleHQiIGxhc3RDbHI9IjAwMDAwMCIgLz48L2E6ZGsxPjxhOmx0MT48YTpzeXNDbHIgdmFsPSJ3aW5kb3ciIGxhc3RDbHI9IkZGRkZGRiIgLz48L2E6bHQxPjxhOmRrMj48YTpzcmdiQ2xyIHZhbD0iMEUyODQxIiAvPjwvYTpkazI+PGE6bHQyPjxhOnNyZ2JDbHIgdmFsPSJFOEU4RTgiIC8+PC9hOmx0Mj48YTphY2NlbnQxPjxhOnNyZ2JDbHIgdmFsPSIxNTYwODIiIC8+PC9hOmFjY2VudDE+PGE6YWNjZW50Mj48YTpzcmdiQ2xyIHZhbD0iRTk3MTMyIiAvPjwvYTphY2NlbnQyPjxhOmFjY2VudDM+PGE6c3JnYkNsciB2YWw9IjE5NkIyNCIgLz48L2E6YWNjZW50Mz48YTphY2NlbnQ0PjxhOnNyZ2JDbHIgdmFsPSIwRjlFRDUiIC8+PC9hOmFjY2VudDQ+PGE6YWNjZW50NT48YTpzcmdiQ2xyIHZhbD0iQTAyQjkzIiAvPjwvYTphY2NlbnQ1PjxhOmFjY2VudDY+PGE6c3JnYkNsciB2YWw9IjRFQTcyRSIgLz48L2E6YWNjZW50Nj48YTpobGluaz48YTpzcmdiQ2xyIHZhbD0iNDY3ODg2IiAvPjwvYTpobGluaz48YTpmb2xIbGluaz48YTpzcmdiQ2xyIHZhbD0iOTY2MDdEIiAvPjwvYTpmb2xIbGluaz48L2E6Y2xyU2NoZW1lPjxhOmZvbnRTY2hlbWUgbmFtZT0iT2ZmaWNlIj48YTptYWpvckZvbnQ+PGE6bGF0aW4gdHlwZWZhY2U9IkFtaXJpIiBwYW5vc2U9IjAyMTEwMDA0MDIwMjAyMDIwMjA0IiAvPjxhOmVhIHR5cGVmYWNlPSIiIC8+PGE6Y3MgdHlwZWZhY2U9IiIgLz48YTpmb250IHNjcmlwdD0iSnBhbiIgdHlwZWZhY2U9Iua4uOOCtOOCt+ODg+OCryBMaWdodCIgLz48YTpmb250IHNjcmlwdD0iSGFuZyIgdHlwZWZhY2U9IuunkeydgCDqs6DrlJUiIC8+PGE6Zm9udCBzY3JpcHQ9IkhhbnMiIHR5cGVmYWNlPSLnrYnnur8gTGlnaHQiIC8+PGE6Zm9udCBzY3JpcHQ9IkhhbnQiIHR5cGVmYWNlPSLmlrDntLDmmI7pq5QiIC8+PGE6Zm9udCBzY3JpcHQ9IkFyYWIiIHR5cGVmYWNlPSJBbWlyaSIgLz48YTpmb250IHNjcmlwdD0iSGViciIgdHlwZWZhY2U9IkFtaXJpIiAvPjxhOmZvbnQgc2NyaXB0PSJUaGFpIiB0eXBlZmFjZT0iQW5nc2FuYSBOZXciIC8+PGE6Zm9udCBzY3JpcHQ9IkV0aGkiIHR5cGVmYWNlPSJOeWFsYSIgLz48YTpmb250IHNjcmlwdD0iQmVuZyIgdHlwZWZhY2U9IlZyaW5kYSIgLz48YTpmb250IHNjcmlwdD0iR3VqciIgdHlwZWZhY2U9IlNocnV0aSIgLz48YTpmb250IHNjcmlwdD0iS2htciIgdHlwZWZhY2U9Ik1vb2xCb3JhbiIgLz48YTpmb250IHNjcmlwdD0iS25kYSIgdHlwZWZhY2U9IlR1bmdhIiAvPjxhOmZvbnQgc2NyaXB0PSJHdXJ1IiB0eXBlZmFjZT0iUmFhdmkiIC8+PGE6Zm9udCBzY3JpcHQ9IkNhbnMiIHR5cGVmYWNlPSJFdXBoZW1pYSIgLz48YTpmb250IHNjcmlwdD0iQ2hlciIgdHlwZWZhY2U9IlBsYW50YWdlbmV0IENoZXJva2VlIiAvPjxhOmZvbnQgc2NyaXB0PSJZaWlpIiB0eXBlZmFjZT0iTWljcm9zb2Z0IFlpIEJhaXRpIiAvPjxhOmZvbnQgc2NyaXB0PSJUaWJ0IiB0eXBlZmFjZT0iTWljcm9zb2Z0IEhpbWFsYXlhIiAvPjxhOmZvbnQgc2NyaXB0PSJUaGFhIiB0eXBlZmFjZT0iTVYgQm9saSIgLz48YTpmb250IHNjcmlwdD0iRGV2YSIgdHlwZWZhY2U9Ik1hbmdhbCIgLz48YTpmb250IHNjcmlwdD0iVGVsdSIgdHlwZWZhY2U9IkdhdXRhbWkiIC8+PGE6Zm9udCBzY3JpcHQ9IlRhbWwiIHR5cGVmYWNlPSJMYXRoYSIgLz48YTpmb250IHNjcmlwdD0iU3lyYyIgdHlwZWZhY2U9IkVzdHJhbmdlbG8gRWRlc3NhIiAvPjxhOmZvbnQgc2NyaXB0PSJPcnlhIiB0eXBlZmFjZT0iS2FsaW5nYSIgLz48YTpmb250IHNjcmlwdD0iTWx5bSIgdHlwZWZhY2U9IkthcnRpa2EiIC8+PGE6Zm9udCBzY3JpcHQ9Ikxhb28iIHR5cGVmYWNlPSJEb2tDaGFtcGEiIC8+PGE6Zm9udCBzY3JpcHQ9IlNpbmgiIHR5cGVmYWNlPSJJc2tvb2xhIFBvdGEiIC8+PGE6Zm9udCBzY3JpcHQ9Ik1vbmciIHR5cGVmYWNlPSJNb25nb2xpYW4gQmFpdGkiIC8+PGE6Zm9udCBzY3JpcHQ9IlZpZXQiIHR5cGVmYWNlPSJBbWlyaSIgLz48YTpmb250IHNjcmlwdD0iVWlnaCIgdHlwZWZhY2U9Ik1pY3Jvc29mdCBVaWdodXIiIC8+PGE6Zm9udCBzY3JpcHQ9Ikdlb3IiIHR5cGVmYWNlPSJTeWxmYWVuIiAvPjxhOmZvbnQgc2NyaXB0PSJBcm1uIiB0eXBlZmFjZT0iQXJpYWwiIC8+PGE6Zm9udCBzY3JpcHQ9IkJ1Z2kiIHR5cGVmYWNlPSJMZWVsYXdhZGVlIFVJIiAvPjxhOmZvbnQgc2NyaXB0PSJCb3BvIiB0eXBlZmFjZT0iTWljcm9zb2Z0IEpoZW5nSGVpIiAvPjxhOmZvbnQgc2NyaXB0PSJKYXZhIiB0eXBlZmFjZT0iSmF2YW5lc2UgVGV4dCIgLz48YTpmb250IHNjcmlwdD0iTGlzdSIgdHlwZWZhY2U9IlNlZ29lIFVJIiAvPjxhOmZvbnQgc2NyaXB0PSJNeW1yIiB0eXBlZmFjZT0iTXlhbm1hciBUZXh0IiAvPjxhOmZvbnQgc2NyaXB0PSJOa29vIiB0eXBlZmFjZT0iRWJyaW1hIiAvPjxhOmZvbnQgc2NyaXB0PSJPbGNrIiB0eXBlZmFjZT0iTmlybWFsYSBVSSIgLz48YTpmb250IHNjcmlwdD0iT3NtYSIgdHlwZWZhY2U9IkVicmltYSIgLz48YTpmb250IHNjcmlwdD0iUGhhZyIgdHlwZWZhY2U9IlBoYWdzcGEiIC8+PGE6Zm9udCBzY3JpcHQ9IlN5cm4iIHR5cGVmYWNlPSJFc3RyYW5nZWxvIEVkZXNzYSIgLz48YTpmb250IHNjcmlwdD0iU3lyaiIgdHlwZWZhY2U9IkVzdHJhbmdlbG8gRWRlc3NhIiAvPjxhOmZvbnQgc2NyaXB0PSJTeXJlIiB0eXBlZmFjZT0iRXN0cmFuZ2VsbyBFZGVzc2EiIC8+PGE6Zm9udCBzY3JpcHQ9IlNvcmEiIHR5cGVmYWNlPSJOaXJtYWxhIFVJIiAvPjxhOmZvbnQgc2NyaXB0PSJUYWxlIiB0eXBlZmFjZT0iTWljcm9zb2Z0IFRhaSBMZSIgLz48YTpmb250IHNjcmlwdD0iVGFsdSIgdHlwZWZhY2U9Ik1pY3Jvc29mdCBOZXcgVGFpIEx1ZSIgLz48YTpmb250IHNjcmlwdD0iVGZuZyIgdHlwZWZhY2U9IkVicmltYSIgLz48L2E6bWFqb3JGb250PjxhOm1pbm9yRm9udD48YTpsYXRpbiB0eXBlZmFjZT0iQW1pcmkiIHBhbm9zZT0iMDIxMTAwMDQwMjAyMDIwMjAyMDQiIC8+PGE6ZWEgdHlwZWZhY2U9IiIgLz48YTpjcyB0eXBlZmFjZT0iIiAvPjxhOmZvbnQgc2NyaXB0PSJKcGFuIiB0eXBlZmFjZT0i5ri45piO5pydIiAvPjxhOmZvbnQgc2NyaXB0PSJIYW5nIiB0eXBlZmFjZT0i66eR7J2AIOqzoOuUlSIgLz48YTpmb250IHNjcmlwdD0iSGFucyIgdHlwZWZhY2U9Iuetiee6vyIgLz48YTpmb250IHNjcmlwdD0iSGFudCIgdHlwZWZhY2U9IuaWsOe0sOaYjumrlCIgLz48YTpmb250IHNjcmlwdD0iQXJhYiIgdHlwZWZhY2U9IkFyaWFsIiAvPjxhOmZvbnQgc2NyaXB0PSJIZWJyIiB0eXBlZmFjZT0iQXJpYWwiIC8+PGE6Zm9udCBzY3JpcHQ9IlRoYWkiIHR5cGVmYWNlPSJDb3JkaWEgTmV3IiAvPjxhOmZvbnQgc2NyaXB0PSJFdGhpIiB0eXBlZmFjZT0iTnlhbGEiIC8+PGE6Zm9udCBzY3JpcHQ9IkJlbmciIHR5cGVmYWNlPSJWcmluZGEiIC8+PGE6Zm9udCBzY3JpcHQ9Ikd1anIiIHR5cGVmYWNlPSJTaHJ1dGkiIC8+PGE6Zm9udCBzY3JpcHQ9IktobXIiIHR5cGVmYWNlPSJEYXVuUGVuaCIgLz48YTpmb250IHNjcmlwdD0iS25kYSIgdHlwZWZhY2U9IlR1bmdhIiAvPjxhOmZvbnQgc2NyaXB0PSJHdXJ1IiB0eXBlZmFjZT0iUmFhdmkiIC8+PGE6Zm9udCBzY3JpcHQ9IkNhbnMiIHR5cGVmYWNlPSJFdXBoZW1pYSIgLz48YTpmb250IHNjcmlwdD0iQ2hlciIgdHlwZWZhY2U9IlBsYW50YWdlbmV0IENoZXJva2VlIiAvPjxhOmZvbnQgc2NyaXB0PSJZaWlpIiB0eXBlZmFjZT0iTWljcm9zb2Z0IFlpIEJhaXRpIiAvPjxhOmZvbnQgc2NyaXB0PSJUaWJ0IiB0eXBlZmFjZT0iTWljcm9zb2Z0IEhpbWFsYXlhIiAvPjxhOmZvbnQgc2NyaXB0PSJUaGFhIiB0eXBlZmFjZT0iTVYgQm9saSIgLz48YTpmb250IHNjcmlwdD0iRGV2YSIgdHlwZWZhY2U9Ik1hbmdhbCIgLz48YTpmb250IHNjcmlwdD0iVGVsdSIgdHlwZWZhY2U9IkdhdXRhbWkiIC8+PGE6Zm9udCBzY3JpcHQ9IlRhbWwiIHR5cGVmYWNlPSJMYXRoYSIgLz48YTpmb250IHNjcmlwdD0iU3lyYyIgdHlwZWZhY2U9IkVzdHJhbmdlbG8gRWRlc3NhIiAvPjxhOmZvbnQgc2NyaXB0PSJPcnlhIiB0eXBlZmFjZT0iS2FsaW5nYSIgLz48YTpmb250IHNjcmlwdD0iTWx5bSIgdHlwZWZhY2U9IkthcnRpa2EiIC8+PGE6Zm9udCBzY3JpcHQ9Ikxhb28iIHR5cGVmYWNlPSJEb2tDaGFtcGEiIC8+PGE6Zm9udCBzY3JpcHQ9IlNpbmgiIHR5cGVmYWNlPSJJc2tvb2xhIFBvdGEiIC8+PGE6Zm9udCBzY3JpcHQ9Ik1vbmciIHR5cGVmYWNlPSJNb25nb2xpYW4gQmFpdGkiIC8+PGE6Zm9udCBzY3JpcHQ9IlZpZXQiIHR5cGVmYWNlPSJBcmlhbCIgLz48YTpmb250IHNjcmlwdD0iVWlnaCIgdHlwZWZhY2U9Ik1pY3Jvc29mdCBVaWdodXIiIC8+PGE6Zm9udCBzY3JpcHQ9Ikdlb3IiIHR5cGVmYWNlPSJTeWxmYWVuIiAvPjxhOmZvbnQgc2NyaXB0PSJBcm1uIiB0eXBlZmFjZT0iQXJpYWwiIC8+PGE6Zm9udCBzY3JpcHQ9IkJ1Z2kiIHR5cGVmYWNlPSJMZWVsYXdhZGVlIFVJIiAvPjxhOmZvbnQgc2NyaXB0PSJCb3BvIiB0eXBlZmFjZT0iTWljcm9zb2Z0IEpoZW5nSGVpIiAvPjxhOmZvbnQgc2NyaXB0PSJKYXZhIiB0eXBlZmFjZT0iSmF2YW5lc2UgVGV4dCIgLz48YTpmb250IHNjcmlwdD0iTGlzdSIgdHlwZWZhY2U9IlNlZ29lIFVJIiAvPjxhOmZvbnQgc2NyaXB0PSJNeW1yIiB0eXBlZmFjZT0iTXlhbm1hciBUZXh0IiAvPjxhOmZvbnQgc2NyaXB0PSJOa29vIiB0eXBlZmFjZT0iRWJyaW1hIiAvPjxhOmZvbnQgc2NyaXB0PSJPbGNrIiB0eXBlZmFjZT0iTmlybWFsYSBVSSIgLz48YTpmb250IHNjcmlwdD0iT3NtYSIgdHlwZWZhY2U9IkVicmltYSIgLz48YTpmb250IHNjcmlwdD0iUGhhZyIgdHlwZWZhY2U9IlBoYWdzcGEiIC8+PGE6Zm9udCBzY3JpcHQ9IlN5cm4iIHR5cGVmYWNlPSJFc3RyYW5nZWxvIEVkZXNzYSIgLz48YTpmb250IHNjcmlwdD0iU3lyaiIgdHlwZWZhY2U9IkVzdHJhbmdlbG8gRWRlc3NhIiAvPjxhOmZvbnQgc2NyaXB0PSJTeXJlIiB0eXBlZmFjZT0iRXN0cmFuZ2VsbyBFZGVzc2EiIC8+PGE6Zm9udCBzY3JpcHQ9IlNvcmEiIHR5cGVmYWNlPSJOaXJtYWxhIFVJIiAvPjxhOmZvbnQgc2NyaXB0PSJUYWxlIiB0eXBlZmFjZT0iTWljcm9zb2Z0IFRhaSBMZSIgLz48YTpmb250IHNjcmlwdD0iVGFsdSIgdHlwZWZhY2U9Ik1pY3Jvc29mdCBOZXcgVGFpIEx1ZSIgLz48YTpmb250IHNjcmlwdD0iVGZuZyIgdHlwZWZhY2U9IkVicmltYSIgLz48L2E6bWlub3JGb250PjwvYTpmb250U2NoZW1lPjxhOmZtdFNjaGVtZSBuYW1lPSJPZmZpY2UiPjxhOmZpbGxTdHlsZUxzdD48YTpzb2xpZEZpbGw+PGE6c2NoZW1lQ2xyIHZhbD0icGhDbHIiIC8+PC9hOnNvbGlkRmlsbD48YTpncmFkRmlsbCByb3RXaXRoU2hhcGU9IjEiPjxhOmdzTHN0PjxhOmdzIHBvcz0iMCI+PGE6c2NoZW1lQ2xyIHZhbD0icGhDbHIiPjxhOmx1bU1vZCB2YWw9IjExMDAwMCIgLz48YTpzYXRNb2QgdmFsPSIxMDUwMDAiIC8+PGE6dGludCB2YWw9IjY3MDAwIiAvPjwvYTpzY2hlbWVDbHI+PC9hOmdzPjxhOmdzIHBvcz0iNTAwMDAiPjxhOnNjaGVtZUNsciB2YWw9InBoQ2xyIj48YTpsdW1Nb2QgdmFsPSIxMDUwMDAiIC8+PGE6c2F0TW9kIHZhbD0iMTAzMDAwIiAvPjxhOnRpbnQgdmFsPSI3MzAwMCIgLz48L2E6c2NoZW1lQ2xyPjwvYTpncz48YTpncyBwb3M9IjEwMDAwMCI+PGE6c2NoZW1lQ2xyIHZhbD0icGhDbHIiPjxhOmx1bU1vZCB2YWw9IjEwNTAwMCIgLz48YTpzYXRNb2QgdmFsPSIxMDkwMDAiIC8+PGE6dGludCB2YWw9IjgxMDAwIiAvPjwvYTpzY2hlbWVDbHI+PC9hOmdzPjwvYTpnc0xzdD48YTpsaW4gYW5nPSI1NDAwMDAwIiBzY2FsZWQ9IjAiIC8+PC9hOmdyYWRGaWxsPjxhOmdyYWRGaWxsIHJvdFdpdGhTaGFwZT0iMSI+PGE6Z3NMc3Q+PGE6Z3MgcG9zPSIwIj48YTpzY2hlbWVDbHIgdmFsPSJwaENsciI+PGE6c2F0TW9kIHZhbD0iMTAzMDAwIiAvPjxhOmx1bU1vZCB2YWw9IjEwMjAwMCIgLz48YTp0aW50IHZhbD0iOTQwMDAiIC8+PC9hOnNjaGVtZUNscj48L2E6Z3M+PGE6Z3MgcG9zPSI1MDAwMCI+PGE6c2NoZW1lQ2xyIHZhbD0icGhDbHIiPjxhOnNhdE1vZCB2YWw9IjExMDAwMCIgLz48YTpsdW1Nb2QgdmFsPSIxMDAwMDAiIC8+PGE6c2hhZGUgdmFsPSIxMDAwMDAiIC8+PC9hOnNjaGVtZUNscj48L2E6Z3M+PGE6Z3MgcG9zPSIxMDAwMDAiPjxhOnNjaGVtZUNsciB2YWw9InBoQ2xyIj48YTpsdW1Nb2QgdmFsPSI5OTAwMCIgLz48YTpzYXRNb2QgdmFsPSIxMjAwMDAiIC8+PGE6c2hhZGUgdmFsPSI3ODAwMCIgLz48L2E6c2NoZW1lQ2xyPjwvYTpncz48L2E6Z3NMc3Q+PGE6bGluIGFuZz0iNTQwMDAwMCIgc2NhbGVkPSIwIiAvPjwvYTpncmFkRmlsbD48L2E6ZmlsbFN0eWxlTHN0PjxhOmxuU3R5bGVMc3Q+PGE6bG4gdz0iNjM1MCIgY2FwPSJmbGF0IiBjbXBkPSJzbmciIGFsZ249ImN0ciI+PGE6c29saWRGaWxsPjxhOnNjaGVtZUNsciB2YWw9InBoQ2xyIiAvPjwvYTpzb2xpZEZpbGw+PGE6cHJzdERhc2ggdmFsPSJzb2xpZCIgLz48YTptaXRlciBsaW09IjgwMDAwMCIgLz48L2E6bG4+PGE6bG4gdz0iMTI3MDAiIGNhcD0iZmxhdCIgY21wZD0ic25nIiBhbGduPSJjdHIiPjxhOnNvbGlkRmlsbD48YTpzY2hlbWVDbHIgdmFsPSJwaENsciIgLz48L2E6c29saWRGaWxsPjxhOnByc3REYXNoIHZhbD0ic29saWQiIC8+PGE6bWl0ZXIgbGltPSI4MDAwMDAiIC8+PC9hOmxuPjxhOmxuIHc9IjE5MDUwIiBjYXA9ImZsYXQiIGNtcGQ9InNuZyIgYWxnbj0iY3RyIj48YTpzb2xpZEZpbGw+PGE6c2NoZW1lQ2xyIHZhbD0icGhDbHIiIC8+PC9hOnNvbGlkRmlsbD48YTpwcnN0RGFzaCB2YWw9InNvbGlkIiAvPjxhOm1pdGVyIGxpbT0iODAwMDAwIiAvPjwvYTpsbj48L2E6bG5TdHlsZUxzdD48YTplZmZlY3RTdHlsZUxzdD48YTplZmZlY3RTdHlsZT48YTplZmZlY3RMc3QgLz48L2E6ZWZmZWN0U3R5bGU+PGE6ZWZmZWN0U3R5bGU+PGE6ZWZmZWN0THN0IC8+PC9hOmVmZmVjdFN0eWxlPjxhOmVmZmVjdFN0eWxlPjxhOmVmZmVjdExzdD48YTpvdXRlclNoZHcgYmx1clJhZD0iNTcxNTAiIGRpc3Q9IjE5MDUwIiBkaXI9IjU0MDAwMDAiIGFsZ249ImN0ciIgcm90V2l0aFNoYXBlPSIwIj48YTpzcmdiQ2xyIHZhbD0iMDAwMDAwIj48YTphbHBoYSB2YWw9IjYzMDAwIiAvPjwvYTpzcmdiQ2xyPjwvYTpvdXRlclNoZHc+PC9hOmVmZmVjdExzdD48L2E6ZWZmZWN0U3R5bGU+PC9hOmVmZmVjdFN0eWxlTHN0PjxhOmJnRmlsbFN0eWxlTHN0PjxhOnNvbGlkRmlsbD48YTpzY2hlbWVDbHIgdmFsPSJwaENsciIgLz48L2E6c29saWRGaWxsPjxhOnNvbGlkRmlsbD48YTpzY2hlbWVDbHIgdmFsPSJwaENsciI+PGE6dGludCB2YWw9Ijk1MDAwIiAvPjxhOnNhdE1vZCB2YWw9IjE3MDAwMCIgLz48L2E6c2NoZW1lQ2xyPjwvYTpzb2xpZEZpbGw+PGE6Z3JhZEZpbGwgcm90V2l0aFNoYXBlPSIxIj48YTpnc0xzdD48YTpncyBwb3M9IjAiPjxhOnNjaGVtZUNsciB2YWw9InBoQ2xyIj48YTp0aW50IHZhbD0iOTMwMDAiIC8+PGE6c2F0TW9kIHZhbD0iMTUwMDAwIiAvPjxhOnNoYWRlIHZhbD0iOTgwMDAiIC8+PGE6bHVtTW9kIHZhbD0iMTAyMDAwIiAvPjwvYTpzY2hlbWVDbHI+PC9hOmdzPjxhOmdzIHBvcz0iNTAwMDAiPjxhOnNjaGVtZUNsciB2YWw9InBoQ2xyIj48YTp0aW50IHZhbD0iOTgwMDAiIC8+PGE6c2F0TW9kIHZhbD0iMTMwMDAwIiAvPjxhOnNoYWRlIHZhbD0iOTAwMDAiIC8+PGE6bHVtTW9kIHZhbD0iMTAzMDAwIiAvPjwvYTpzY2hlbWVDbHI+PC9hOmdzPjxhOmdzIHBvcz0iMTAwMDAwIj48YTpzY2hlbWVDbHIgdmFsPSJwaENsciI+PGE6c2hhZGUgdmFsPSI2MzAwMCIgLz48YTpzYXRNb2QgdmFsPSIxMjAwMDAiIC8+PC9hOnNjaGVtZUNscj48L2E6Z3M+PC9hOmdzTHN0PjxhOmxpbiBhbmc9IjU0MDAwMDAiIHNjYWxlZD0iMCIgLz48L2E6Z3JhZEZpbGw+PC9hOmJnRmlsbFN0eWxlTHN0PjwvYTpmbXRTY2hlbWU+PC9hOnRoZW1lRWxlbWVudHM+PGE6b2JqZWN0RGVmYXVsdHMgLz48YTpleHRyYUNsclNjaGVtZUxzdCAvPjxhOmV4dExzdD48YTpleHQgdXJpPSJ7MDVBNEMyNUMtMDg1RS00MzQwLTg1QTMtQTU1MzFFNTEwREIyfSI+PHRobTE1OnRoZW1lRmFtaWx5IHhtbG5zOnRobTE1PSJodHRwOi8vc2NoZW1hcy5taWNyb3NvZnQuY29tL29mZmljZS90aGVtZW1sLzIwMTIvbWFpbiIgbmFtZT0iT2ZmaWNlIFRoZW1lIiBpZD0iezJFMTQyQTJDLUNEMTYtNDJENi04NzNBLUMyNkQyQTA1MDZGQX0iIHZpZD0iezFCRERGRjUyLTZDRDYtNDBBNS1BQjNDLTY4RUIyRjFFNEQwQX0iIC8+PC9hOmV4dD48L2E6ZXh0THN0PjwvYTp0aGVtZT4=",
"word/settings.xml": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPHc6c2V0dGluZ3MgeG1sbnM6bWM9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9tYXJrdXAtY29tcGF0aWJpbGl0eS8yMDA2IiB4bWxuczpvPSJ1cm46c2NoZW1hcy1taWNyb3NvZnQtY29tOm9mZmljZTpvZmZpY2UiIHhtbG5zOnI9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2L3JlbGF0aW9uc2hpcHMiIHhtbG5zOm09Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2L21hdGgiIHhtbG5zOnY9InVybjpzY2hlbWFzLW1pY3Jvc29mdC1jb206dm1sIiB4bWxuczp3MTA9InVybjpzY2hlbWFzLW1pY3Jvc29mdC1jb206b2ZmaWNlOndvcmQiIHhtbG5zOnc9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy93b3JkcHJvY2Vzc2luZ21sLzIwMDYvbWFpbiIgeG1sbnM6dzE0PSJodHRwOi8vc2NoZW1hcy5taWNyb3NvZnQuY29tL29mZmljZS93b3JkLzIwMTAvd29yZG1sIiB4bWxuczp3MTU9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQvMjAxMi93b3JkbWwiIHhtbG5zOncxNmNleD0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZC8yMDE4L3dvcmRtbC9jZXgiIHhtbG5zOncxNmNpZD0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZC8yMDE2L3dvcmRtbC9jaWQiIHhtbG5zOncxNj0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZC8yMDE4L3dvcmRtbCIgeG1sbnM6dzE2ZHU9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQvMjAyMy93b3JkbWwvd29yZDE2ZHUiIHhtbG5zOncxNnNkdGRoPSJodHRwOi8vc2NoZW1hcy5taWNyb3NvZnQuY29tL29mZmljZS93b3JkLzIwMjAvd29yZG1sL3NkdGRhdGFoYXNoIiB4bWxuczp3MTZzZHRmbD0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZC8yMDI0L3dvcmRtbC9zZHRmb3JtYXRsb2NrIiB4bWxuczp3MTZzZT0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZC8yMDE1L3dvcmRtbC9zeW1leCIgeG1sbnM6c2w9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9zY2hlbWFMaWJyYXJ5LzIwMDYvbWFpbiIgbWM6SWdub3JhYmxlPSJ3MTQgdzE1IHcxNnNlIHcxNmNpZCB3MTYgdzE2Y2V4IHcxNnNkdGRoIHcxNnNkdGZsIHcxNmR1Ij48dzp6b29tIHc6cGVyY2VudD0iMTAwIiAvPjx3OmVtYmVkVHJ1ZVR5cGVGb250cyAvPjx3OnNhdmVTdWJzZXRGb250cyAvPjx3OnByb29mU3RhdGUgdzpzcGVsbGluZz0iY2xlYW4iIC8+PHc6ZGVmYXVsdFRhYlN0b3Agdzp2YWw9IjcyMCIgLz48dzpjaGFyYWN0ZXJTcGFjaW5nQ29udHJvbCB3OnZhbD0iZG9Ob3RDb21wcmVzcyIgLz48dzpjb21wYXQ+PHc6dXNlRkVMYXlvdXQgLz48dzpjb21wYXRTZXR0aW5nIHc6bmFtZT0iY29tcGF0aWJpbGl0eU1vZGUiIHc6dXJpPSJodHRwOi8vc2NoZW1hcy5taWNyb3NvZnQuY29tL29mZmljZS93b3JkIiB3OnZhbD0iMTUiIC8+PHc6Y29tcGF0U2V0dGluZyB3Om5hbWU9Im92ZXJyaWRlVGFibGVTdHlsZUZvbnRTaXplQW5kSnVzdGlmaWNhdGlvbiIgdzp1cmk9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQiIHc6dmFsPSIxIiAvPjx3OmNvbXBhdFNldHRpbmcgdzpuYW1lPSJlbmFibGVPcGVuVHlwZUZlYXR1cmVzIiB3OnVyaT0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZCIgdzp2YWw9IjEiIC8+PHc6Y29tcGF0U2V0dGluZyB3Om5hbWU9ImRvTm90RmxpcE1pcnJvckluZGVudHMiIHc6dXJpPSJodHRwOi8vc2NoZW1hcy5taWNyb3NvZnQuY29tL29mZmljZS93b3JkIiB3OnZhbD0iMSIgLz48dzpjb21wYXRTZXR0aW5nIHc6bmFtZT0iZGlmZmVyZW50aWF0ZU11bHRpcm93VGFibGVIZWFkZXJzIiB3OnVyaT0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZCIgdzp2YWw9IjEiIC8+PHc6Y29tcGF0U2V0dGluZyB3Om5hbWU9InVzZVdvcmQyMDEzVHJhY2tCb3R0b21IeXBoZW5hdGlvbiIgdzp1cmk9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQiIHc6dmFsPSIwIiAvPjwvdzpjb21wYXQ+PHc6cnNpZHM+PHc6cnNpZFJvb3Qgdzp2YWw9IjAwQzQ3MUZGIiAvPjx3OnJzaWQgdzp2YWw9IjAwMDMxMjEzIiAvPjx3OnJzaWQgdzp2YWw9IjAwMDU2QkExIiAvPjx3OnJzaWQgdzp2YWw9IjAwMEIwQjVDIiAvPjx3OnJzaWQgdzp2YWw9IjAwMEMwRjlEIiAvPjx3OnJzaWQgdzp2YWw9IjAwMEUxNTAyIiAvPjx3OnJzaWQgdzp2YWw9IjAwMEU3NEM1IiAvPjx3OnJzaWQgdzp2YWw9IjAwMTE2QjAyIiAvPjx3OnJzaWQgdzp2YWw9IjAwMUM2RkI5IiAvPjx3OnJzaWQgdzp2YWw9IjAwMjM0Q0IzIiAvPjx3OnJzaWQgdzp2YWw9IjAwMjQxMkNBIiAvPjx3OnJzaWQgdzp2YWw9IjAwMjYxN0FBIiAvPjx3OnJzaWQgdzp2YWw9IjAwMjYzREQ5IiAvPjx3OnJzaWQgdzp2YWw9IjAwMjcxMUZEIiAvPjx3OnJzaWQgdzp2YWw9IjAwMjk2NUFFIiAvPjx3OnJzaWQgdzp2YWw9IjAwMkEwNkQ3IiAvPjx3OnJzaWQgdzp2YWw9IjAwMkU0MzZDIiAvPjx3OnJzaWQgdzp2YWw9IjAwMzcxMzVGIiAvPjx3OnJzaWQgdzp2YWw9IjAwMzgwNEZDIiAvPjx3OnJzaWQgdzp2YWw9IjAwNDgwMDY1IiAvPjx3OnJzaWQgdzp2YWw9IjAwNEU3NEMyIiAvPjx3OnJzaWQgdzp2YWw9IjAwNTQ1REIxIiAvPjx3OnJzaWQgdzp2YWw9IjAwNUM0MjBBIiAvPjx3OnJzaWQgdzp2YWw9IjAwNUYxNzFDIiAvPjx3OnJzaWQgdzp2YWw9IjAwNUYxQzFDIiAvPjx3OnJzaWQgdzp2YWw9IjAwNjAxMDhCIiAvPjx3OnJzaWQgdzp2YWw9IjAwNjE1MDhBIiAvPjx3OnJzaWQgdzp2YWw9IjAwNkExNDY3IiAvPjx3OnJzaWQgdzp2YWw9IjAwNkIzQTIxIiAvPjx3OnJzaWQgdzp2YWw9IjAwNkMxRkUwIiAvPjx3OnJzaWQgdzp2YWw9IjAwNzgyRjlBIiAvPjx3OnJzaWQgdzp2YWw9IjAwN0IzRDY2IiAvPjx3OnJzaWQgdzp2YWw9IjAwN0YxNThEIiAvPjx3OnJzaWQgdzp2YWw9IjAwODAyRDA5IiAvPjx3OnJzaWQgdzp2YWw9IjAwODQ0NTlBIiAvPjx3OnJzaWQgdzp2YWw9IjAwOEI3RDhDIiAvPjx3OnJzaWQgdzp2YWw9IjAwOEUxNkM3IiAvPjx3OnJzaWQgdzp2YWw9IjAwOTU0NjEwIiAvPjx3OnJzaWQgdzp2YWw9IjAwOTU1QUZCIiAvPjx3OnJzaWQgdzp2YWw9IjAwOTg3RDU0IiAvPjx3OnJzaWQgdzp2YWw9IjAwOUIzQ0I2IiAvPjx3OnJzaWQgdzp2YWw9IjAwQTEwQTZEIiAvPjx3OnJzaWQgdzp2YWw9IjAwQTEzRTVFIiAvPjx3OnJzaWQgdzp2YWw9IjAwQTI3NzhDIiAvPjx3OnJzaWQgdzp2YWw9IjAwQTYyMzY2IiAvPjx3OnJzaWQgdzp2YWw9IjAwQjE0NTdBIiAvPjx3OnJzaWQgdzp2YWw9IjAwQjQxQ0U3IiAvPjx3OnJzaWQgdzp2YWw9IjAwQjU1REYwIiAvPjx3OnJzaWQgdzp2YWw9IjAwQjczQkI2IiAvPjx3OnJzaWQgdzp2YWw9IjAwQkI2NkMzIiAvPjx3OnJzaWQgdzp2YWw9IjAwQkU1OTQzIiAvPjx3OnJzaWQgdzp2YWw9IjAwQzQ3MUZGIiAvPjx3OnJzaWQgdzp2YWw9IjAwQzcyNUYzIiAvPjx3OnJzaWQgdzp2YWw9IjAwQ0QyMTRCIiAvPjx3OnJzaWQgdzp2YWw9IjAwQ0YxOTg0IiAvPjx3OnJzaWQgdzp2YWw9IjAwRDA2MzIxIiAvPjx3OnJzaWQgdzp2YWw9IjAwRDM3OUY2IiAvPjx3OnJzaWQgdzp2YWw9IjAwREMzRUM1IiAvPjx3OnJzaWQgdzp2YWw9IjAwRTc0RDVDIiAvPjx3OnJzaWQgdzp2YWw9IjAwRjAwNjFBIiAvPjx3OnJzaWQgdzp2YWw9IjAwRkQxN0NDIiAvPjx3OnJzaWQgdzp2YWw9IjAwRkQ1RTY4IiAvPjx3OnJzaWQgdzp2YWw9IjAwRkUyNEVCIiAvPjx3OnJzaWQgdzp2YWw9IjAwRkY3MTMzIiAvPjwvdzpyc2lkcz48bTptYXRoUHI+PG06bWF0aEZvbnQgbTp2YWw9IkNhbWJyaWEgTWF0aCIgLz48bTpicmtCaW4gbTp2YWw9ImJlZm9yZSIgLz48bTpicmtCaW5TdWIgbTp2YWw9Ii0tIiAvPjxtOnNtYWxsRnJhYyBtOnZhbD0iMCIgLz48bTpkaXNwRGVmIC8+PG06bE1hcmdpbiBtOnZhbD0iMCIgLz48bTpyTWFyZ2luIG06dmFsPSIwIiAvPjxtOmRlZkpjIG06dmFsPSJjZW50ZXJHcm91cCIgLz48bTp3cmFwSW5kZW50IG06dmFsPSIxNDQwIiAvPjxtOmludExpbSBtOnZhbD0ic3ViU3VwIiAvPjxtOm5hcnlMaW0gbTp2YWw9InVuZE92ciIgLz48L206bWF0aFByPjx3OnRoZW1lRm9udExhbmcgdzp2YWw9ImVuLVVTIiB3OmJpZGk9ImFyLVNBIiAvPjx3OmNsclNjaGVtZU1hcHBpbmcgdzpiZzE9ImxpZ2h0MSIgdzp0MT0iZGFyazEiIHc6YmcyPSJsaWdodDIiIHc6dDI9ImRhcmsyIiB3OmFjY2VudDE9ImFjY2VudDEiIHc6YWNjZW50Mj0iYWNjZW50MiIgdzphY2NlbnQzPSJhY2NlbnQzIiB3OmFjY2VudDQ9ImFjY2VudDQiIHc6YWNjZW50NT0iYWNjZW50NSIgdzphY2NlbnQ2PSJhY2NlbnQ2IiB3Omh5cGVybGluaz0iaHlwZXJsaW5rIiB3OmZvbGxvd2VkSHlwZXJsaW5rPSJmb2xsb3dlZEh5cGVybGluayIgLz48dzpkZWNpbWFsU3ltYm9sIHc6dmFsPSIuIiAvPjx3Omxpc3RTZXBhcmF0b3Igdzp2YWw9IjsiIC8+PHcxNDpkb2NJZCB3MTQ6dmFsPSIzQzBENUMxQiIgLz48dzE1OmNoYXJ0VHJhY2tpbmdSZWZCYXNlZCAvPjx3MTU6ZG9jSWQgdzE1OnZhbD0iezhDODU1QjU5LUE5REQtMEI0Ni05MEMxLTZFRjg0QkM3RTE3Qn0iIC8+PC93OnNldHRpbmdzPg==",
"word/styles.xml": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPHc6c3R5bGVzIHhtbG5zOnc9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy93b3JkcHJvY2Vzc2luZ21sLzIwMDYvbWFpbiIgeG1sbnM6cj0iaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURvY3VtZW50LzIwMDYvcmVsYXRpb25zaGlwcyI+PHc6ZG9jRGVmYXVsdHM+PHc6clByRGVmYXVsdD48dzpyUHI+PHc6ckZvbnRzIHc6YXNjaWk9IkFtaXJpIiB3OmVhc3RBc2lhPSJBbWlyaSIgdzpoQW5zaT0iQW1pcmkiIHc6Y3M9IkFtaXJpIiAvPjx3OmJpZGkgLz48dzpzeiB3OnZhbD0iMjYiIC8+PHc6c3pDcyB3OnZhbD0iMjYiIC8+PHc6bGFuZyB3OnZhbD0iZW4tVVMiIHc6YmlkaT0iYXItU0EiIC8+PC93OnJQcj48L3c6clByRGVmYXVsdD48dzpwUHJEZWZhdWx0Pjx3OnBQcj48dzpiaWRpIC8+PHc6amMgdzp2YWw9ImJvdGgiIC8+PHc6c3BhY2luZyB3OmxpbmU9IjM2MCIgdzpsaW5lUnVsZT0iYXV0byIgLz48L3c6cFByPjwvdzpwUHJEZWZhdWx0Pjwvdzpkb2NEZWZhdWx0cz48dzpzdHlsZSB3OnR5cGU9InBhcmFncmFwaCIgdzpkZWZhdWx0PSIxIiB3OnN0eWxlSWQ9Ik5vcm1hbCI+PHc6bmFtZSB3OnZhbD0iTm9ybWFsIiAvPjx3OnFGb3JtYXQgLz48L3c6c3R5bGU+PHc6c3R5bGUgdzp0eXBlPSJwYXJhZ3JhcGgiIHc6c3R5bGVJZD0iVGl0bGUiPjx3Om5hbWUgdzp2YWw9IlRpdGxlIiAvPjx3OmJhc2VkT24gdzp2YWw9Ik5vcm1hbCIgLz48dzpxRm9ybWF0IC8+PC93OnN0eWxlPjx3OnN0eWxlIHc6dHlwZT0iY2hhcmFjdGVyIiB3OmRlZmF1bHQ9IjEiIHc6c3R5bGVJZD0iRGVmYXVsdFBhcmFncmFwaEZvbnQiPjx3Om5hbWUgdzp2YWw9IkRlZmF1bHQgUGFyYWdyYXBoIEZvbnQiIC8+PHc6dWlQcmlvcml0eSB3OnZhbD0iMSIgLz48dzpzZW1pSGlkZGVuIC8+PHc6dW5oaWRlV2hlblVzZWQgLz48L3c6c3R5bGU+PC93OnN0eWxlcz4=",
"word/fontTable.xml": "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pg0KPHc6Zm9udHMgeG1sbnM6bWM9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9tYXJrdXAtY29tcGF0aWJpbGl0eS8yMDA2IiB4bWxuczpyPSJodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzIiB4bWxuczp3PSJodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvd29yZHByb2Nlc3NpbmdtbC8yMDA2L21haW4iIHhtbG5zOncxND0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZC8yMDEwL3dvcmRtbCIgeG1sbnM6dzE1PSJodHRwOi8vc2NoZW1hcy5taWNyb3NvZnQuY29tL29mZmljZS93b3JkLzIwMTIvd29yZG1sIiB4bWxuczp3MTZjZXg9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQvMjAxOC93b3JkbWwvY2V4IiB4bWxuczp3MTZjaWQ9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQvMjAxNi93b3JkbWwvY2lkIiB4bWxuczp3MTY9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQvMjAxOC93b3JkbWwiIHhtbG5zOncxNmR1PSJodHRwOi8vc2NoZW1hcy5taWNyb3NvZnQuY29tL29mZmljZS93b3JkLzIwMjMvd29yZG1sL3dvcmQxNmR1IiB4bWxuczp3MTZzZHRkaD0iaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS9vZmZpY2Uvd29yZC8yMDIwL3dvcmRtbC9zZHRkYXRhaGFzaCIgeG1sbnM6dzE2c2R0Zmw9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQvMjAyNC93b3JkbWwvc2R0Zm9ybWF0bG9jayIgeG1sbnM6dzE2c2U9Imh0dHA6Ly9zY2hlbWFzLm1pY3Jvc29mdC5jb20vb2ZmaWNlL3dvcmQvMjAxNS93b3JkbWwvc3ltZXgiIG1jOklnbm9yYWJsZT0idzE0IHcxNSB3MTZzZSB3MTZjaWQgdzE2IHcxNmNleCB3MTZzZHRkaCB3MTZzZHRmbCB3MTZkdSI+PHc6Zm9udCB3Om5hbWU9IlRpbWVzIE5ldyBSb21hbiI+PHc6cGFub3NlMSB3OnZhbD0iMDIwMjA2MDMwNTA0MDUwMjAzMDQiIC8+PHc6Y2hhcnNldCB3OnZhbD0iMDAiIC8+PHc6ZmFtaWx5IHc6dmFsPSJyb21hbiIgLz48dzpwaXRjaCB3OnZhbD0idmFyaWFibGUiIC8+PHc6c2lnIHc6dXNiMD0iRTAwMDJFRkYiIHc6dXNiMT0iQzAwMDc4NUIiIHc6dXNiMj0iMDAwMDAwMDkiIHc6dXNiMz0iMDAwMDAwMDAiIHc6Y3NiMD0iMDAwMDAxRkYiIHc6Y3NiMT0iMDAwMDAwMDAiIC8+PC93OmZvbnQ+PHc6Zm9udCB3Om5hbWU9IkFwdG9zIj48dzpwYW5vc2UxIHc6dmFsPSIwMjBCMDAwNDAyMDIwMjAyMDIwNCIgLz48dzpjaGFyc2V0IHc6dmFsPSIwMCIgLz48dzpmYW1pbHkgdzp2YWw9InN3aXNzIiAvPjx3OnBpdGNoIHc6dmFsPSJ2YXJpYWJsZSIgLz48dzpzaWcgdzp1c2IwPSIyMDAwMDI4NyIgdzp1c2IxPSIwMDAwMDAwMyIgdzp1c2IyPSIwMDAwMDAwMCIgdzp1c2IzPSIwMDAwMDAwMCIgdzpjc2IwPSIwMDAwMDE5RiIgdzpjc2IxPSIwMDAwMDAwMCIgLz48L3c6Zm9udD48dzpmb250IHc6bmFtZT0iQXJpYWwiPjx3OnBhbm9zZTEgdzp2YWw9IjAyMEIwNjA0MDIwMjAyMDIwMjA0IiAvPjx3OmNoYXJzZXQgdzp2YWw9IjAwIiAvPjx3OmZhbWlseSB3OnZhbD0ic3dpc3MiIC8+PHc6cGl0Y2ggdzp2YWw9InZhcmlhYmxlIiAvPjx3OnNpZyB3OnVzYjA9IkUwMDAyRUZGIiB3OnVzYjE9IkMwMDA3ODQzIiB3OnVzYjI9IjAwMDAwMDA5IiB3OnVzYjM9IjAwMDAwMDAwIiB3OmNzYjA9IjAwMDAwMUZGIiB3OmNzYjE9IjAwMDAwMDAwIiAvPjwvdzpmb250Pjx3OmZvbnQgdzpuYW1lPSJBcHRvcyBEaXNwbGF5Ij48dzpwYW5vc2UxIHc6dmFsPSIwMjBCMDAwNDAyMDIwMjAyMDIwNCIgLz48dzpjaGFyc2V0IHc6dmFsPSIwMCIgLz48dzpmYW1pbHkgdzp2YWw9InN3aXNzIiAvPjx3OnBpdGNoIHc6dmFsPSJ2YXJpYWJsZSIgLz48dzpzaWcgdzp1c2IwPSIyMDAwMDI4NyIgdzp1c2IxPSIwMDAwMDAwMyIgdzp1c2IyPSIwMDAwMDAwMCIgdzp1c2IzPSIwMDAwMDAwMCIgdzpjc2IwPSIwMDAwMDE5RiIgdzpjc2IxPSIwMDAwMDAwMCIgLz48L3c6Zm9udD48dzpmb250IHc6bmFtZT0iQ29uc29sYXMiPjx3OnBhbm9zZTEgdzp2YWw9IjAyMEIwNjA5MDIwMjA0MDMwMjA0IiAvPjx3OmNoYXJzZXQgdzp2YWw9IjAwIiAvPjx3OmZhbWlseSB3OnZhbD0ibW9kZXJuIiAvPjx3OnBpdGNoIHc6dmFsPSJmaXhlZCIgLz48dzpzaWcgdzp1c2IwPSJFMDAwMDZGRiIgdzp1c2IxPSIwMDAwRkNGRiIgdzp1c2IyPSIwMDAwMDAwMSIgdzp1c2IzPSIwMDAwMDAwMCIgdzpjc2IwPSIwMDAwMDE5RiIgdzpjc2IxPSIwMDAwMDAwMCIgLz48L3c6Zm9udD48dzpmb250IHc6bmFtZT0iQ291cmllciBOZXciPjx3OnBhbm9zZTEgdzp2YWw9IjAyMDcwMzA5MDIwMjA1MDIwNDA0IiAvPjx3OmNoYXJzZXQgdzp2YWw9IjAwIiAvPjx3OmZhbWlseSB3OnZhbD0ibW9kZXJuIiAvPjx3OnBpdGNoIHc6dmFsPSJmaXhlZCIgLz48dzpzaWcgdzp1c2IwPSJFMDAwMkVGRiIgdzp1c2IxPSJDMDAwNzg0MyIgdzp1c2IyPSIwMDAwMDAwOSIgdzp1c2IzPSIwMDAwMDAwMCIgdzpjc2IwPSIwMDAwMDFGRiIgdzpjc2IxPSIwMDAwMDAwMCIgLz48L3c6Zm9udD48dzpmb250IHc6bmFtZT0iQW1pcmkiPjx3OnBhbm9zZTEgdzp2YWw9IjAyMDAwMDAwMDAwMDAwMDAwMDAwIiAvPjx3OmNoYXJzZXQgdzp2YWw9IjAwIiAvPjx3OmZhbWlseSB3OnZhbD0icm9tYW4iIC8+PHc6cGl0Y2ggdzp2YWw9InZhcmlhYmxlIiAvPjx3OnNpZyB3OnVzYjA9IjAwMDAwMDAwIiB3OnVzYjE9IjAwMDAwMDAwIiB3OnVzYjI9IjAwMDAwMDAwIiB3OnVzYjM9IjAwMDAwMDAwIiB3OmNzYjA9IjAwMDAwMUZGIiB3OmNzYjE9IjAwMDAwMDAwIiAvPjx3OmVtYmVkUmVndWxhciByOmlkPSJySWQxIiB3OmZvbnRLZXk9IntCMUE2QzBERS0yRjRFLTRBMTEtOUMzRC03RTVGMEExQjJDM0R9IiB3OnN1YnNldHRlZD0iMSIgLz48L3c6Zm9udD48L3c6Zm9udHM+"
};

  /* ---------- base64 ---------- */
  var B64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
  function b64(s) {
    var out = [], i, c1, c2, c3, c4;
    s = String(s).replace(/[^A-Za-z0-9+/=]/g, "");
    for (i = 0; i < s.length; i += 4) {
      c1 = B64.indexOf(s.charAt(i)); c2 = B64.indexOf(s.charAt(i + 1));
      c3 = B64.indexOf(s.charAt(i + 2)); c4 = B64.indexOf(s.charAt(i + 3));
      out.push(((c1 << 2) | (c2 >> 4)) & 255);
      if (c3 >= 0) out.push(((c2 << 4) | (c3 >> 2)) & 255);
      if (c4 >= 0) out.push(((c3 << 6) | c4) & 255);
    }
    return new Uint8Array(out);
  }
  function utf8(str) {
    if (root.TextEncoder) return new root.TextEncoder().encode(str);
    var s = unescape(encodeURIComponent(str)), a = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) a[i] = s.charCodeAt(i);
    return a;
  }

  /* ---------- crc32 / zip ---------- */
  var CRCT = (function () {
    var t = new Int32Array(256), c, n, k;
    for (n = 0; n < 256; n++) { c = n; for (k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c; }
    return t;
  })();
  function crc32(buf) {
    var c = -1;
    for (var i = 0; i < buf.length; i++) c = (c >>> 8) ^ CRCT[(c ^ buf[i]) & 255];
    return (c ^ -1) >>> 0;
  }
  function zip(files) {
    var locals = [], centrals = [], offset = 0, i;
    function u16(v) { return [v & 255, (v >> 8) & 255]; }
    function u32(v) { return [v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255]; }
    for (i = 0; i < files.length; i++) {
      var name = utf8(files[i].name), data = files[i].data, crc = crc32(data);
      var head = [].concat(u32(0x04034b50), u16(20), u16(0x0800), u16(0),
        u16(0), u16(0), u32(crc), u32(data.length), u32(data.length),
        u16(name.length), u16(0));
      locals.push({ head: head, name: name, data: data });
      var cd = [].concat(u32(0x02014b50), u16(20), u16(20), u16(0x0800), u16(0),
        u16(0), u16(0), u32(crc), u32(data.length), u32(data.length),
        u16(name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(offset));
      for (j = 0; j < name.length; j++) cd.push(name[j]);
      centrals.push(cd);
      offset += head.length + name.length + data.length;
    }
    var size = 0;
    for (i = 0; i < locals.length; i++) size += locals[i].head.length + locals[i].name.length + locals[i].data.length;
    var cdSize = 0;
    for (i = 0; i < centrals.length; i++) cdSize += centrals[i].length;
    var out = new Uint8Array(size + cdSize + 22), p = 0, j;
    function put(arr) { for (var k = 0; k < arr.length; k++) out[p++] = arr[k] & 255; }
    for (i = 0; i < locals.length; i++) {
      put(locals[i].head); put(Array.prototype.slice.call(locals[i].name));
      put(Array.prototype.slice.call(locals[i].data));
    }
    for (i = 0; i < centrals.length; i++) put(centrals[i]);
    put([].concat(u32(0x06054b50), u16(0), u16(0), u16(files.length), u16(files.length),
      u32(cdSize), u32(size), u16(0)));
    return out;
  }

  /* ---------- document.xml ---------- */
  var DARK = "0F0E0D", LIGHT = "ECE5D8", ACCENT = "D2764A";

  function xesc(s) {
    return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;")
      .replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function rpr(sz, color, bold) {
    return '<w:rPr><w:rFonts w:ascii="' + FONT_NAME + '" w:hAnsi="' + FONT_NAME +
      '" w:cs="' + FONT_NAME + '" />' + (bold ? "<w:b /><w:bCs />" : "") +
      '<w:color w:val="' + color + '" /><w:sz w:val="' + sz + '" /><w:szCs w:val="' + sz +
      '" /><w:rtl /></w:rPr>';
  }
  function para(text, sz, color, o) {
    o = o || {};
    return '<w:p><w:pPr><w:bidi /><w:jc w:val="' + (o.center ? "center" : "both") + '" />' +
      '<w:spacing w:before="' + (o.before || 0) + '" w:after="' + (o.after == null ? 120 : o.after) +
      '" w:line="' + (o.line || 360) + '" w:lineRule="auto" />' +
      (o.pageBreak ? "<w:pageBreakBefore />" : "") + "</w:pPr>" +
      '<w:r>' + rpr(sz, color, o.bold) + '<w:t xml:space="preserve">' + xesc(text) + "</w:t></w:r></w:p>";
  }

  function buildDocumentXml(chapters, opts) {
    opts = opts || {};
    var title = opts.title || "";
    var author = opts.author || "";
    var print = opts.mode === "print";
    /* A4 16838 twips minus 2 x 567 margins = 15704: every row is at least a full
       page tall, so each chapter starts on a fresh page and the black cell covers it */
    var ROW_H = 15704;
    var out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
      '<w:background w:color="' + DARK + '" />', "<w:body>",
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct" /><w:tblLayout w:type="fixed" />' +
      '<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto" />' +
      '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto" />' +
      '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto" />' +
      '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto" />' +
      '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto" />' +
      '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto" /></w:tblBorders>' +
      '<w:tblCellMar><w:top w:w="454" w:type="dxa" /><w:left w:w="567" w:type="dxa" />' +
      '<w:bottom w:w="454" w:type="dxa" /><w:right w:w="567" w:type="dxa" /></w:tblCellMar>' +
      '</w:tblPr><w:tblGrid><w:gridCol w:w="10772" /></w:tblGrid>'];

    function rowStart() {
      return '<w:tr><w:trPr><w:trHeight w:val="' + ROW_H + '" w:hRule="atLeast" /></w:trPr>' +
        '<w:tc><w:tcPr><w:tcW w:w="5000" w:type="pct" />' +
        '<w:shd w:val="clear" w:color="auto" w:fill="' + DARK + '" />' +
        '<w:vAlign w:val="top" /></w:tcPr>';
    }
    var rowEnd = "</w:tc></w:tr>";

    /* title page */
    out.push(rowStart());
    out.push(para("", 24, LIGHT, { after: print ? 480 : 1440 }));
    out.push(para(title, print ? 56 : 72, ACCENT, { center: true, bold: true, after: 240 }));
    out.push(para("رواية — بقلم " + author, 28, LIGHT, { center: true, after: 120 }));
    out.push(rowEnd);

    (chapters || []).forEach(function (c) {
      var t = String(c.title == null ? "" : c.title).replace(/\s+/g, " ").trim() || "فصل";
      var head = /^الفصل\b/.test(t) ? t : "الفصل " + c.order + " — " + t;
      out.push(rowStart());
      out.push(para(head, 36, ACCENT, { center: true, bold: true, after: 320 }));
      String(c.content == null ? "" : c.content).split(/\r?\n/).forEach(function (line) {
        var s = line.replace(/\s+/g, " ").trim();
        if (s) out.push(para(s, 26, LIGHT, {}));
      });
      out.push(rowEnd);
    });

    out.push("</w:tbl>");
    /* A4, 1 cm margins: the table covers the sheet, so the shading reaches the edge */
    out.push('<w:sectPr><w:pgSz w:w="11906" w:h="16838" />' +
      '<w:pgMar w:top="567" w:right="567" w:bottom="567" w:left="567" w:header="0" w:footer="0" w:gutter="0" />' +
      "<w:bidi /><w:cols w:space=\"708\" /></w:sectPr></w:body></w:document>");
    return out.join("");
  }

  /* ---------- package ---------- */
  var FONT_URL = "writer-font.odttf";
  var FT_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf" />' +
    "</Relationships>";

  function toStr(u8) {
    if (root.TextDecoder) return new root.TextDecoder("utf-8").decode(u8);
    var s = "", i;
    for (i = 0; i < u8.length; i++) s += String.fromCharCode(u8[i]);
    return decodeURIComponent(escape(s));
  }

  var fontPromise = null;
  function loadFont() {
    if (fontPromise) return fontPromise;
    fontPromise = new Promise(function (resolve) {
      try {
        root.fetch(FONT_URL, { cache: "force-cache" }).then(function (r) {
          if (!r.ok) throw new Error("font " + r.status);
          return r.arrayBuffer();
        }).then(function (buf) { resolve(new Uint8Array(buf)); })
          .catch(function () { resolve(null); });
      } catch (e) { resolve(null); }
    });
    return fontPromise;
  }

  function buildBytes(chapters, opts, font) {
    opts = opts || {};
    var map = {}, k;
    for (k in PARTS) {
      if (Object.prototype.hasOwnProperty.call(PARTS, k)) map[k] = b64(PARTS[k]);
    }
    if (font && font.length) {
      map[FONT_PATH] = font;
      map["word/_rels/fontTable.xml.rels"] = utf8(FT_RELS);
    } else if (map["word/fontTable.xml"]) {
      /* no font available: keep the package consistent by dropping the embed entry */
      map["word/fontTable.xml"] = utf8(toStr(map["word/fontTable.xml"]).replace(/<w:embedRegular[^>]*\/>/, ""));
    }
    map["word/document.xml"] = utf8(buildDocumentXml(chapters, opts));
    var files = [];
    for (k in map) if (Object.prototype.hasOwnProperty.call(map, k)) files.push({ name: k, data: map[k] });
    return zip(files);
  }

  function buildBlob(chapters, opts) {
    var want = !(opts && opts.embed === false);
    return (want ? loadFont() : Promise.resolve(null)).then(function (font) {
      return new root.Blob([buildBytes(chapters, opts, font)],
        { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
    });
  }

  root.BalDocx = {
    version: "3",
    fontName: FONT_NAME,
    fontKey: FONT_KEY,
    fontPath: FONT_PATH,
    buildDocumentXml: buildDocumentXml,
    buildBytes: buildBytes,
    buildBlob: buildBlob
  };
  if (typeof module !== "undefined" && module.exports) module.exports = root.BalDocx;
})(typeof window !== "undefined" ? window : globalThis);
