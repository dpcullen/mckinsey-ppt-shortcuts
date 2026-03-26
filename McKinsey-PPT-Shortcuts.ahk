; ============================================================
; McKINSEY POWERPOINT KEYBOARD SHORTCUTS  v1.0
; ============================================================
; INSTALLATION:
;   1. Install AutoHotkey v2 (free): https://www.autohotkey.com
;   2. Double-click this file to activate shortcuts
;   3. A green "H" icon will appear in your Windows taskbar
;   4. To stop: right-click the H icon > Exit
;   5. Shortcuts only work when PowerPoint is your active window
; ============================================================

#Requires AutoHotkey v2.0
#SingleInstance Force

; ─── Global storage for Copy/Paste Position ─────────────────
global g_posLeft  := 0
global g_posTop   := 0

; ─── Global storage for Pickup/Apply Style ──────────────────
global g_fontSize   := 0
global g_fontBold   := 0
global g_fontItalic := 0
global g_fontColor  := 0
global g_fillColor  := 0
global g_fillVis    := 0

; ────────────────────────────────────────────────────────────
; HELPER FUNCTIONS
; ────────────────────────────────────────────────────────────

GetPPT() {
    try {
        return ComObject("PowerPoint.Application")
    } catch {
        MsgBox "PowerPoint is not open.", "McK Shortcuts", 48
        return 0
    }
}

GetShapes(ppt) {
    try {
        sel := ppt.ActiveWindow.Selection
        if (sel.Type = 2)
            return sel.ShapeRange
    }
    MsgBox "Please select one or more shapes first.", "McK Shortcuts", 48
    return 0
}

GetSlide(ppt) {
    try {
        return ppt.ActiveWindow.View.Slide
    } catch {
        MsgBox "Could not access the active slide.", "McK Shortcuts", 48
        return 0
    }
}

Flash(msg) {
    ToolTip msg
    SetTimer(() => ToolTip(), -2000)
}

; ============================================================
; SHORTCUTS — ACTIVE ONLY WHEN POWERPOINT IS FOCUSED
; ============================================================
#HotIf WinActive("ahk_exe POWERPNT.EXE")

; ────────────────────────────────────────────────────────────
; WORD WRAP
; ────────────────────────────────────────────────────────────

^7:: {                                              ; Ctrl+7 — Word Wrap ON
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    loop shapes.Count
        try shapes.Item(A_Index).TextFrame.WordWrap := -1
    Flash("Word wrap ON")
}

^+7:: {                                             ; Ctrl+Shift+7 — Word Wrap OFF
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    loop shapes.Count
        try shapes.Item(A_Index).TextFrame.WordWrap := 0
    Flash("Word wrap OFF")
}

; ────────────────────────────────────────────────────────────
; QUICK KEYS REFERENCE CARD   Ctrl+Alt+Q
; ────────────────────────────────────────────────────────────

^!q:: {
    MsgBox(
        "McKINSEY POWERPOINT SHORTCUTS`n" .
        "──────────────────────────────────────`n" .
        "Ctrl+7           Word Wrap ON`n" .
        "Ctrl+Shift+7     Word Wrap OFF`n" .
        "Alt+Z            Make Same Size`n" .
        "Ctrl+Shift+E     Make Same Height`n" .
        "Ctrl+Alt+E       Make Same Width`n" .
        "Alt+Q            Insert Textbox`n" .
        "Alt+G            Align & Group panel`n" .
        "Ctrl+1           Copy Position`n" .
        "Ctrl+2           Paste Position`n" .
        "Ctrl+3           Normal View`n" .
        "Ctrl+4           Slide Sorter View`n" .
        "Ctrl+5           Fit to Window`n" .
        "Ctrl+6           Insert Flag`n" .
        "Ctrl+0           Insert Yellow Sticky`n" .
        "Ctrl+Alt+S       Insert Sticker`n" .
        "Ctrl+Alt+L       Insert Legend / Source`n" .
        "Ctrl+Alt+M       Align Middle (vertical)`n" .
        "Ctrl+Alt+C       Align Center (horizontal)`n" .
        "Ctrl+Alt+Left    Align Left`n" .
        "Ctrl+Alt+Right   Align Right`n" .
        "Ctrl+Alt+Up      Align Top`n" .
        "Ctrl+Alt+Down    Align Bottom`n" .
        "Alt+Shift+H      Distribute Horizontally`n" .
        "Alt+Shift+V      Distribute Vertically`n" .
        "Ctrl+Alt+T       Paste Unformatted Text`n" .
        "Ctrl+G           Group`n" .
        "Ctrl+Shift+G     Ungroup`n" .
        "Ctrl+Shift+C     Pickup Style`n" .
        "Ctrl+Shift+V     Apply Style`n" .
        "Ctrl+Shift+O     Change Font Size`n" .
        "Ctrl+Shift+L     Line Spacing dialog`n" .
        "Ctrl+Alt+F       Insert Footnote`n" .
        "Alt+]            Bring Forward`n" .
        "Alt+Shift+]      Bring to Front`n" .
        "Alt+[            Send Backward`n" .
        "Alt+Shift+[      Send to Back`n" .
        "Ctrl+Alt+P       Green Print (Grayscale)`n" .
        "Ctrl+Alt+2       Green Print 2 per page`n" .
        "Ctrl+Alt+4       Green Print 4 per page`n" .
        "Ctrl+M           Insert New Slide (built-in)`n" .
        "Alt+Shift+Right  Increase List Level (built-in)`n" .
        "Alt+Shift+Left   Decrease List Level (built-in)`n" .
        "Ctrl+Alt+Q       Show this reference card",
        "McK Quick Keys Reference", 64)
}

; ────────────────────────────────────────────────────────────
; MAKE SAME SIZE / HEIGHT / WIDTH
; ────────────────────────────────────────────────────────────

!z:: {                                              ; Alt+Z — Make Same Size
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    if shapes.Count < 2 {
        MsgBox "Select at least 2 shapes.", "McK Shortcuts", 48
        return
    }
    w := shapes.Item(1).Width
    h := shapes.Item(1).Height
    loop shapes.Count - 1 {
        shapes.Item(A_Index + 1).Width  := w
        shapes.Item(A_Index + 1).Height := h
    }
    Flash("Matched size — " shapes.Count " shapes")
}

^+e:: {                                             ; Ctrl+Shift+E — Make Same Height
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    if shapes.Count < 2 {
        MsgBox "Select at least 2 shapes.", "McK Shortcuts", 48
        return
    }
    h := shapes.Item(1).Height
    loop shapes.Count - 1
        shapes.Item(A_Index + 1).Height := h
    Flash("Matched height — " shapes.Count " shapes")
}

^!e:: {                                             ; Ctrl+Alt+E — Make Same Width
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    if shapes.Count < 2 {
        MsgBox "Select at least 2 shapes.", "McK Shortcuts", 48
        return
    }
    w := shapes.Item(1).Width
    loop shapes.Count - 1
        shapes.Item(A_Index + 1).Width := w
    Flash("Matched width — " shapes.Count " shapes")
}

; ────────────────────────────────────────────────────────────
; INSERT TEXTBOX   Alt+Q
; ────────────────────────────────────────────────────────────

!q:: {
    if !(ppt := GetPPT()) || !(slide := GetSlide(ppt))
        return
    sw := ppt.ActivePresentation.PageSetup.SlideWidth
    sh := ppt.ActivePresentation.PageSetup.SlideHeight
    tb := slide.Shapes.AddTextbox(1, sw/2 - 100, sh/2 - 20, 200, 40)
    tb.Select
}

; ────────────────────────────────────────────────────────────
; ALIGN AND GROUP PANEL   Alt+G  (opens the Arrange panel)
; ────────────────────────────────────────────────────────────

!g:: {
    if !(ppt := GetPPT())
        return
    ppt.ActiveWindow.Activate
    ; Open the Selection & Arrange pane via Format tab
    try ppt.CommandBars.ExecuteMso("ArrangingObjects")
    catch {
        ; Fallback: navigate ribbon to Drawing Tools Format > Arrange
        SendInput "!jp"
    }
}

; ────────────────────────────────────────────────────────────
; COPY / PASTE POSITION
; ────────────────────────────────────────────────────────────

^1:: {                                              ; Ctrl+1 — Copy Position
    global g_posLeft, g_posTop
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    if shapes.Count != 1 {
        MsgBox "Select exactly 1 shape to copy its position.", "McK Shortcuts", 48
        return
    }
    g_posLeft := shapes.Item(1).Left
    g_posTop  := shapes.Item(1).Top
    Flash("Position copied  (" Round(g_posLeft) "pt, " Round(g_posTop) "pt)")
}

^2:: {                                              ; Ctrl+2 — Paste Position
    global g_posLeft, g_posTop
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    loop shapes.Count {
        shapes.Item(A_Index).Left := g_posLeft
        shapes.Item(A_Index).Top  := g_posTop
    }
    Flash("Position pasted to " shapes.Count " shape(s)")
}

; ────────────────────────────────────────────────────────────
; VIEWS
; ────────────────────────────────────────────────────────────

^3:: {                                              ; Ctrl+3 — Normal View
    if !(ppt := GetPPT())
        return
    ppt.ActiveWindow.ViewType := 1  ; ppViewNormal
}

^4:: {                                              ; Ctrl+4 — Slide Sorter View
    if !(ppt := GetPPT())
        return
    ppt.ActiveWindow.ViewType := 3  ; ppViewSlideSorter
}

^5:: {                                              ; Ctrl+5 — Fit to Window
    if !(ppt := GetPPT())
        return
    try ppt.CommandBars.ExecuteMso("ViewZoomFitPage")
    catch {
        ppt.ActiveWindow.View.Zoom := 66
    }
}

; ────────────────────────────────────────────────────────────
; INSERT SHAPES
; ────────────────────────────────────────────────────────────

^6:: {                                              ; Ctrl+6 — Insert Flag (red burst)
    if !(ppt := GetPPT()) || !(slide := GetSlide(ppt))
        return
    ; msoShapeIrregularSeal2 = 84
    flag := slide.Shapes.AddShape(84, 30, 30, 36, 36)
    flag.Fill.ForeColor.RGB := 255      ; Red  (VBA: R=255,G=0,B=0 → 255)
    flag.Line.Visible := 0
    flag.Select
}

^0:: {                                              ; Ctrl+0 — Insert Yellow Sticky
    if !(ppt := GetPPT()) || !(slide := GetSlide(ppt))
        return
    sw := ppt.ActivePresentation.PageSetup.SlideWidth
    sh := ppt.ActivePresentation.PageSetup.SlideHeight
    sticky := slide.Shapes.AddShape(1, sw/2 - 75, sh/2 - 60, 150, 120)
    sticky.Fill.ForeColor.RGB := 65535  ; Yellow (R=255,G=255,B=0 → 65535)
    sticky.Line.ForeColor.RGB := 52428  ; Darker yellow border
    sticky.Line.Weight := 0.75
    sticky.TextFrame.TextRange.Text := "Note"
    sticky.TextFrame.TextRange.Font.Size := 10
    sticky.Select
}

^!s:: {                                             ; Ctrl+Alt+S — Insert Sticker (callout)
    if !(ppt := GetPPT()) || !(slide := GetSlide(ppt))
        return
    sw := ppt.ActivePresentation.PageSetup.SlideWidth
    sh := ppt.ActivePresentation.PageSetup.SlideHeight
    ; msoShapeRoundedRectangle = 5
    sticker := slide.Shapes.AddShape(5, sw/2 - 75, sh/2 - 40, 150, 80)
    sticker.Fill.ForeColor.RGB := 16777215   ; White
    sticker.Line.ForeColor.RGB := 12632256   ; Light gray
    sticker.TextFrame.TextRange.Text := "Sticker"
    sticker.Select
}

^!l:: {                                             ; Ctrl+Alt+L — Insert Legend / Source box
    if !(ppt := GetPPT()) || !(slide := GetSlide(ppt))
        return
    sw := ppt.ActivePresentation.PageSetup.SlideWidth
    sh := ppt.ActivePresentation.PageSetup.SlideHeight
    legend := slide.Shapes.AddTextbox(1, 20, sh - 42, sw - 40, 28)
    legend.TextFrame.TextRange.Text := "Source: "
    legend.TextFrame.TextRange.Font.Size := 8
    legend.Select
}

; ────────────────────────────────────────────────────────────
; ALIGNMENT
; ────────────────────────────────────────────────────────────

^!m:: {                                             ; Ctrl+Alt+M — Align Middle (vertical)
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    shapes.Align(4, 0)  ; msoAlignMiddles
}

^!c:: {                                             ; Ctrl+Alt+C — Align Center (horizontal)
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    shapes.Align(2, 0)  ; msoAlignCenters
}

^!Left:: {                                          ; Ctrl+Alt+← — Align Left
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    shapes.Align(0, 0)  ; msoAlignLefts
}

^!Right:: {                                         ; Ctrl+Alt+→ — Align Right
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    shapes.Align(3, 0)  ; msoAlignRights
}

^!Up:: {                                            ; Ctrl+Alt+↑ — Align Top
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    shapes.Align(1, 0)  ; msoAlignTops
}

^!Down:: {                                          ; Ctrl+Alt+↓ — Align Bottom
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    shapes.Align(5, 0)  ; msoAlignBottoms
}

; ────────────────────────────────────────────────────────────
; DISTRIBUTE
; ────────────────────────────────────────────────────────────

!+h:: {                                             ; Alt+Shift+H — Distribute Horizontally
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    shapes.Distribute(0, 0)  ; msoDistributeHorizontally
}

!+v:: {                                             ; Alt+Shift+V — Distribute Vertically
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    shapes.Distribute(1, 0)  ; msoDistributeVertically
}

; ────────────────────────────────────────────────────────────
; PASTE UNFORMATTED TEXT   Ctrl+Alt+T
; ────────────────────────────────────────────────────────────

^!t:: {
    ; Grab the plain text from clipboard, re-set it without formatting, then paste
    textOnly := A_Clipboard
    A_Clipboard := ""
    A_Clipboard := textOnly
    ClipWait 1
    Send "^v"
}

; ────────────────────────────────────────────────────────────
; GROUP / UNGROUP
; ────────────────────────────────────────────────────────────

^g:: {                                              ; Ctrl+G — Group
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    if shapes.Count < 2 {
        MsgBox "Select at least 2 shapes to group.", "McK Shortcuts", 48
        return
    }
    try {
        grouped := shapes.Group()
        grouped.Select
        Flash("Grouped " shapes.Count " shapes")
    } catch as e {
        MsgBox "Could not group: " e.Message, "McK Shortcuts", 48
    }
}

^+g:: {                                             ; Ctrl+Shift+G — Ungroup
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    try {
        shapes.Ungroup()
        Flash("Ungrouped")
    } catch as e {
        MsgBox "Could not ungroup: " e.Message, "McK Shortcuts", 48
    }
}

; ────────────────────────────────────────────────────────────
; PICKUP / APPLY STYLE
; ────────────────────────────────────────────────────────────

^+c:: {                                             ; Ctrl+Shift+C — Pickup Style
    global g_fontSize, g_fontBold, g_fontItalic, g_fontColor, g_fillColor, g_fillVis
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    if shapes.Count != 1 {
        MsgBox "Select exactly 1 shape to pick up its style.", "McK Shortcuts", 48
        return
    }
    shape := shapes.Item(1)
    try {
        tr := shape.TextFrame.TextRange
        g_fontSize  := tr.Font.Size
        g_fontBold  := tr.Font.Bold
        g_fontItalic := tr.Font.Italic
        g_fontColor := tr.Font.Color.RGB
    }
    try {
        g_fillColor := shape.Fill.ForeColor.RGB
        g_fillVis   := shape.Fill.Visible
    }
    Flash("Style picked up ✓")
}

^+v:: {                                             ; Ctrl+Shift+V — Apply Style
    global g_fontSize, g_fontBold, g_fontItalic, g_fontColor, g_fillColor, g_fillVis
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    loop shapes.Count {
        shape := shapes.Item(A_Index)
        try {
            tr := shape.TextFrame.TextRange
            if g_fontSize > 0
                tr.Font.Size   := g_fontSize
            tr.Font.Bold   := g_fontBold
            tr.Font.Italic := g_fontItalic
            tr.Font.Color.RGB := g_fontColor
        }
        try {
            if g_fillVis = -1
                shape.Fill.ForeColor.RGB := g_fillColor
        }
    }
    Flash("Style applied to " shapes.Count " shape(s)")
}

; ────────────────────────────────────────────────────────────
; CHANGE FONT SIZE   Ctrl+Shift+O
; ────────────────────────────────────────────────────────────

^+o:: {
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    try current := shapes.Item(1).TextFrame.TextRange.Font.Size
    catch current := 12
    result := InputBox("Enter new font size (pt):", "McK — Change Font Size", "w220 h100", current)
    if result.Result = "OK" && IsNumber(result.Value) {
        sz := Number(result.Value)
        loop shapes.Count
            try shapes.Item(A_Index).TextFrame.TextRange.Font.Size := sz
        Flash("Font size → " sz "pt")
    }
}

; ────────────────────────────────────────────────────────────
; LIST LINE SPACING   Ctrl+Shift+L
; ────────────────────────────────────────────────────────────

^+l:: {
    if !(ppt := GetPPT())
        return
    ppt.ActiveWindow.Activate
    try ppt.CommandBars.ExecuteMso("ParagraphDialog")
    catch {
        ; Fallback ribbon navigation
        SendInput "!h"
        Sleep 150
        SendInput "al"
    }
}

; ────────────────────────────────────────────────────────────
; INSERT FOOTNOTE   Ctrl+Alt+F
; ────────────────────────────────────────────────────────────

^!f:: {
    if !(ppt := GetPPT()) || !(slide := GetSlide(ppt))
        return
    sw := ppt.ActivePresentation.PageSetup.SlideWidth
    sh := ppt.ActivePresentation.PageSetup.SlideHeight
    fn := slide.Shapes.AddTextbox(1, 20, sh - 42, sw - 40, 28)
    fn.TextFrame.TextRange.Text := "1. "
    fn.TextFrame.TextRange.Font.Size := 8
    fn.Select
}

; ────────────────────────────────────────────────────────────
; LAYER ORDER (Z-ORDER)
; ────────────────────────────────────────────────────────────

!]:: {                                              ; Alt+] — Bring Forward
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    loop shapes.Count
        shapes.Item(A_Index).ZOrder(2)  ; msoBringForward
    Flash("Brought forward")
}

!+]:: {                                             ; Alt+Shift+] — Bring to Front
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    loop shapes.Count
        shapes.Item(A_Index).ZOrder(0)  ; msoBringToFront
    Flash("Brought to front")
}

![:: {                                              ; Alt+[ — Send Backward
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    loop shapes.Count
        shapes.Item(A_Index).ZOrder(3)  ; msoSendBackward
    Flash("Sent backward")
}

!+[:: {                                             ; Alt+Shift+[ — Send to Back
    if !(ppt := GetPPT()) || !(shapes := GetShapes(ppt))
        return
    loop shapes.Count
        shapes.Item(A_Index).ZOrder(1)  ; msoSendToBack
    Flash("Sent to back")
}

; ────────────────────────────────────────────────────────────
; GREEN PRINT  (Grayscale printing)
; ────────────────────────────────────────────────────────────

^!p:: {                                             ; Ctrl+Alt+P — Full slides, grayscale
    if !(ppt := GetPPT())
        return
    try {
        po := ppt.ActivePresentation.PrintOptions
        po.OutputType     := 1   ; ppPrintOutputSlides
        po.PrintColorType := 2   ; ppPrintGrayscale
        ppt.ActivePresentation.PrintOut
    } catch {
        Send "^p"
    }
}

^!2:: {                                             ; Ctrl+Alt+2 — 2 slides per page, grayscale
    if !(ppt := GetPPT())
        return
    try {
        po := ppt.ActivePresentation.PrintOptions
        po.OutputType     := 4   ; ppPrintOutputTwoSlideHandouts
        po.PrintColorType := 2   ; ppPrintGrayscale
        ppt.ActivePresentation.PrintOut
    } catch {
        Send "^p"
    }
}

^!4:: {                                             ; Ctrl+Alt+4 — 4 slides per page, grayscale
    if !(ppt := GetPPT())
        return
    try {
        po := ppt.ActivePresentation.PrintOptions
        po.OutputType     := 8   ; ppPrintOutputFourSlideHandouts
        po.PrintColorType := 2   ; ppPrintGrayscale
        ppt.ActivePresentation.PrintOut
    } catch {
        Send "^p"
    }
}

; ────────────────────────────────────────────────────────────
; ALREADY BUILT INTO POWERPOINT — no override needed
; ────────────────────────────────────────────────────────────
; Ctrl+M       → Insert New Slide
; Ctrl+G       → Group          (overridden above for reliability)
; Ctrl+Shift+G → Ungroup        (overridden above for reliability)
; Alt+Shift+Right → Increase List Level  (works in text edit mode)
; Alt+Shift+Left  → Decrease List Level  (works in text edit mode)
; Ctrl+Space   → Apply Default Text Format (built-in behavior kept)
; ────────────────────────────────────────────────────────────

#HotIf  ; End PowerPoint-only section
