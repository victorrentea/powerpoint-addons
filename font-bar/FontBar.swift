// 🔤 Font bar, native side: a small panel stuck in PowerPoint's title bar, right of
// the deck's name, with the selection's font name and size — editable.
// Child of server.js (font-bar.js), which only keeps it alive; it exits when its
// stdin closes (the server is gone).
// It asks PowerPoint itself, over AppleScript, what the selection's font is and
// sets it the same way — any deck, Victor Tools open or not. That takes the
// Automation permission (System Settings › Privacy › Automation), asked once.
// Window frames come from CGWindowList, which gives them to everyone.
// Left of the boxes, a ⭐ button opens/closes the Animation Pane: PowerPoint lets
// no add-in and no Quick Access Toolbar have it, so the bar presses the ribbon's
// own button over Accessibility (System Settings › Privacy › Accessibility, once).
// Next to it, a 🔍 button — and ⌘⌃3 from any app — opens the slide search: a
// Spotlight-like panel that asks the slide search server (127.0.0.1:55131) as
// you type, shows the best slides of all decks as a grid of thumbnails, and
// opens the picked one in PowerPoint, at that slide.
import AppKit
import Carbon.HIToolbox

let powerPointBundle = "com.microsoft.Powerpoint"
let paneButtonWidth: CGFloat = 30
let barWidth: CGFloat = 228 + 2 * (paneButtonWidth + 4)
let slideSearchURL = ProcessInfo.processInfo.environment["SLIDE_SEARCH_URL"] ?? "http://127.0.0.1:55131"
let barHeight: CGFloat = 26
// Measured on PowerPoint 16.10x: the title row's middle is 20 pt below the
// window's top; the comments icon starts ~165 pt left of its right edge.
let titleRowMiddle: CGFloat = 20
let rightInset: CGFloat = 180
let fieldFont = NSFont.systemFont(ofSize: 14)
let sizes: [Double] = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96]

// The font of the selection: nil name/size when mixed.
struct Selection: Equatable {
  let name: String?
  let size: Double?
  let sample: String?   // the selected text, or the word at the caret
}

// PowerPoint over AppleScript, on a queue of its own: an Apple Event waits for
// PowerPoint, which can be busy (a dialog, a save) — never on the main thread.
// The selection: the selected text if there is some; otherwise (a caret, or
// shapes selected as objects) all the text of the selected shapes.
final class PowerPointScript {
  private let queue = DispatchQueue(label: "font-bar.applescript")
  private var reader: NSAppleScript?
  private var lastError: String?
  private static let US = "\u{1F}", RS = "\u{1E}"

  // Names clash with PowerPoint's terms (full, out, offset…): every variable is v-something.
  private static let readSource = """
    on fontOf(vRange)
      tell application "Microsoft PowerPoint"
        set vFont to font of vRange
        set vName to font name of vFont
        set vSize to font size of vFont
      end tell
      if vName is missing value then set vName to ""
      if vSize is missing value then set vSize to 0
      return vName & (character id 31) & (vSize as text)
    end fontOf
    set vUS to character id 31
    set vRS to character id 30
    with timeout of 2 seconds
      tell application "Microsoft PowerPoint"
        if (count of document windows) = 0 then return "none"
        set vSel to selection of active window
        set vType to selection type of vSel
        if vType is selection type text then
          set vRange to text range of vSel
          set vProps to properties of vRange
          set vWhole to ""
          try
            set vWhole to content of text range of text frame of shape 1 of shape range of vSel
          end try
          return "text" & vRS & my fontOf(vRange) & vRS & ((offset of vProps) as text) & vUS & ((text length of vProps) as text) & vRS & vWhole
        else if vType is selection type shapes then
          set vOut to "shapes"
          set vShapes to shape range of vSel
          repeat with i from 1 to count of shapes of vShapes
            try
              set vShape to shape i of vShapes
              if has text of text frame of vShape then set vOut to vOut & vRS & my fontOf(text range of text frame of vShape)
            end try
          end repeat
          return vOut
        else
          return "other"
        end if
      end tell
    end timeout
    """

  // The selection's font, or nil when there's no text to show (no deck, a
  // picture, the slide sorter, PowerPoint busy).
  func read(_ done: @escaping (Selection?) -> Void) {
    queue.async {
      if self.reader == nil {
        self.reader = NSAppleScript(source: Self.readSource)
        var err: NSDictionary?
        self.reader?.compileAndReturnError(&err)
        if let err { log("read script does not compile: \(err)") }
      }
      var err: NSDictionary?
      let out = self.reader?.executeAndReturnError(&err).stringValue
      // Once per new error, not every 0.8 s; -1712 is PowerPoint busy, -1728 nothing selected.
      let code = err?[NSAppleScript.errorNumber] as? Int
      let message = err.map { "read: \($0[NSAppleScript.errorMessage] ?? $0)" }
      if message != self.lastError, code != -1712, code != -1728 { message.map(log) }
      self.lastError = message
      let sel = out.flatMap(Self.parse)
      DispatchQueue.main.async { done(sel) }
    }
  }

  static func parse(_ out: String) -> Selection? {
    let records = out.components(separatedBy: RS)
    func font(_ r: String) -> (String?, Double?) {
      let f = r.components(separatedBy: US)
      let name = f.first.flatMap { $0.isEmpty ? nil : $0 }
      let size = f.count > 1 ? Double(f[1].replacingOccurrences(of: ",", with: ".")).flatMap { $0 > 0 ? $0 : nil } : nil
      return (name, size)
    }
    switch records.first {
    case "text" where records.count >= 4:
      let (name, size) = font(records[1])
      let pos = records[2].components(separatedBy: US).compactMap { Int($0) }
      let whole = records[3...].joined(separator: RS)
      return Selection(name: name, size: size, sample: pos.count == 2 ? sample(whole, offset: pos[0], length: pos[1]) : nil)
    case "shapes" where records.count >= 2:
      let fonts = records.dropFirst().map(font)
      return Selection(name: common(fonts.map { $0.0 }), size: common(fonts.map { $0.1 }), sample: nil)
    default:
      return nil
    }
  }

  // One value when they all agree, nil when mixed or missing.
  static func common<T: Hashable>(_ values: [T?]) -> T? {
    let set = Set(values)
    return set.count == 1 ? set.first! : nil
  }

  // What the font list draws in each font: the selected text (first line), or
  // the word the caret is in or next to. PowerPoint counts from 1, in UTF-16 units.
  static func sample(_ whole: String, offset: Int, length: Int) -> String? {
    let text = whole as NSString
    let start = max(0, min(text.length, offset - 1))
    var picked: String
    if length > 0 {
      picked = text.substring(with: NSRange(location: start, length: min(length, text.length - start)))
    } else {
      let word = try! NSRegularExpression(pattern: "[\\p{L}\\p{N}_'’-]")
      func isWord(_ i: Int) -> Bool {
        word.firstMatch(in: whole, range: NSRange(location: i, length: 1)) != nil
      }
      var a = start, b = start
      while a > 0 && isWord(a - 1) { a -= 1 }
      while b < text.length && isWord(b) { b += 1 }
      picked = text.substring(with: NSRange(location: a, length: b - a))
    }
    let line = picked.components(separatedBy: CharacterSet(charactersIn: "\r\n\u{0B}"))
      .map { $0.trimmingCharacters(in: .whitespaces) }.first { !$0.isEmpty } ?? ""
    if line.isEmpty { return nil }
    return line.count > 24 ? String(line.prefix(23)) + "…" : line
  }

  // Sets the font name or size on the selection, as `read` sees it.
  func apply(name: String? = nil, size: Double? = nil, then done: @escaping () -> Void) {
    let property: String
    if let name {
      let quoted = name.replacingOccurrences(of: "\\", with: "\\\\").replacingOccurrences(of: "\"", with: "\\\"")
      property = "font name of font of vRange to \"\(quoted)\""
    } else if let size {
      property = "font size of font of vRange to \(size)"
    } else { return }
    let source = """
      with timeout of 5 seconds
        tell application "Microsoft PowerPoint"
          set vSel to selection of active window
          if selection type of vSel is selection type text then
            set vRange to text range of vSel
            set \(property)
          else if selection type of vSel is selection type shapes then
            set vShapes to shape range of vSel
            repeat with i from 1 to count of shapes of vShapes
              try
                set vShape to shape i of vShapes
                if has text of text frame of vShape then
                  set vRange to text range of text frame of vShape
                  set \(property)
                end if
              end try
            end repeat
          end if
        end tell
      end timeout
      """
    queue.async {
      var err: NSDictionary?
      NSAppleScript(source: source)?.executeAndReturnError(&err)
      if let err { log("apply: \(err[NSAppleScript.errorMessage] ?? err)") }
      DispatchQueue.main.async(execute: done)
    }
  }

  static func quoted(_ text: String) -> String {
    "\"" + text.replacingOccurrences(of: "\\", with: "\\\\").replacingOccurrences(of: "\"", with: "\\\"") + "\""
  }

  private static let openDecksSource = """
    with timeout of 5 seconds
      tell application "Microsoft PowerPoint"
        set vNames to full name of every presentation
      end tell
    end timeout
    set AppleScript's text item delimiters to linefeed
    set vJoined to vNames as text
    set AppleScript's text item delimiters to ""
    return vJoined
    """

  // The window of that deck, in normal view, at that slide (the last one if the
  // deck is shorter); hidden slides too. Returns where it landed.
  private static func goToSlideSource(deck: String, slide: Int) -> String {
    """
    with timeout of 10 seconds
      tell application "Microsoft PowerPoint"
        repeat with i from 1 to count of document windows
          set vWin to document window i
          if full name of presentation of vWin is \(quoted(deck)) then
            set vSlide to \(slide)
            set vCount to count of slides of presentation of vWin
            if vSlide > vCount then set vSlide to vCount
            if view type of vWin is not normal view then set view type of vWin to normal view
            go to slide (view of vWin) number vSlide
            return (slide index of slide of view of vWin) as text
          end if
        end repeat
        return "no window"
      end tell
    end timeout
    """
  }

  // Same file under two paths (Google Drive shows up both as ~/My Drive and
  // under ~/Library/CloudStorage): compared by what's on disk, not by spelling.
  private static func sameFile(_ a: String, _ b: String) -> Bool {
    if a == b { return true }
    func id(_ path: String) -> NSObject? {
      (try? URL(fileURLWithPath: path).resourceValues(forKeys: [.fileResourceIdentifierKey]))?.fileResourceIdentifier as? NSObject
    }
    guard let x = id(a), let y = id(b) else { return false }
    return x.isEqual(y)
  }

  // Opens the deck at `path` and shows slide `slide` (1-based) for editing; never
  // a slide show. A deck already open is not opened twice: its window comes to
  // the front — by opening it again under the path PowerPoint has it, the one
  // thing that raises a window (`set index of window` is accepted and ignored).
  // Opened by LaunchServices like a double click, not by AppleScript's `open`,
  // which makes sandboxed PowerPoint ask for access to the file. Then it waits
  // for the deck to load (60 s at most), in short steps on the queue, so the
  // font keeps being read meanwhile. `done(landed, message)`: landed on that slide?
  func goTo(path: String, slide: Int, done: @escaping (Bool, String) -> Void) {
    func finish(_ ok: Bool, _ message: String) { DispatchQueue.main.async { done(ok, message) } }
    func run(_ source: String) -> (String?, String?) {
      var err: NSDictionary?
      let out = NSAppleScript(source: source)?.executeAndReturnError(&err).stringValue
      return (out, err.map { "\($0[NSAppleScript.errorMessage] ?? $0)" })
    }
    func openName() -> String? {
      run(Self.openDecksSource).0?.components(separatedBy: "\n").first { !$0.isEmpty && Self.sameFile($0, path) }
    }
    let deadline = Date().addingTimeInterval(60)
    var last = "PowerPoint has not opened it"
    func step() {
      if let name = openName() {
        let (out, err) = run(Self.goToSlideSource(deck: name, slide: slide))
        if let at = out.flatMap({ Int($0) }) {
          return finish(at == slide, at == slide ? "at slide \(at) of \(name)" : "wanted slide \(slide), landed on \(at) of \(name)")
        }
        last = err ?? out ?? last
      }
      if Date() > deadline { return finish(false, "gave up on \(path): \(last)") }
      queue.asyncAfter(deadline: .now() + 0.3, execute: step)
    }
    queue.async {
      guard FileManager.default.fileExists(atPath: path) else { return finish(false, "no such file: \(path)") }
      guard let app = NSWorkspace.shared.urlForApplication(withBundleIdentifier: powerPointBundle) else {
        return finish(false, "PowerPoint is not installed")
      }
      let running = !NSRunningApplication.runningApplications(withBundleIdentifier: powerPointBundle).isEmpty
      let target = (running ? openName() : nil) ?? path
      NSWorkspace.shared.open([URL(fileURLWithPath: target)], withApplicationAt: app,
                              configuration: NSWorkspace.OpenConfiguration()) { _, error in
        if let error { log("goto: opening \(target): \(error.localizedDescription)") }
      }
      step()
    }
  }
}

// PowerPoint's own Animation Pane icon, so the button reads as that button: an
// orange star with a small blue gear at its lower right, the gear cut out of the
// star so the two stay apart on any background.
func animationPaneIcon() -> NSImage {
  let size = NSSize(width: 20, height: 18)
  let image = NSImage(size: size, flipped: false) { _ in
    func symbol(_ name: String, _ points: CGFloat, _ color: NSColor) -> NSImage {
      let config = NSImage.SymbolConfiguration(pointSize: points, weight: .regular)
        .applying(.init(paletteColors: [color]))
      return NSImage(systemSymbolName: name, accessibilityDescription: nil)!.withSymbolConfiguration(config)!
    }
    let star = symbol("star.fill", 14, NSColor(srgbRed: 0.96, green: 0.58, blue: 0.16, alpha: 1))
    star.draw(in: NSRect(x: 1, y: 3, width: star.size.width, height: star.size.height))
    let gearRect = NSRect(x: 10, y: 0, width: 10, height: 10)
    NSGraphicsContext.current?.compositingOperation = .clear
    NSBezierPath(ovalIn: gearRect.insetBy(dx: -1, dy: -1)).fill()
    NSGraphicsContext.current?.compositingOperation = .sourceOver
    let gear = symbol("gearshape.fill", 9, NSColor(srgbRed: 0.29, green: 0.62, blue: 0.95, alpha: 1))
    gear.draw(in: NSRect(x: gearRect.midX - gear.size.width / 2, y: gearRect.midY - gear.size.height / 2,
                         width: gear.size.width, height: gear.size.height))
    return true
  }
  image.accessibilityDescription = "Animation Pane"
  return image
}

// The Animation Pane, opened or closed the way a click on Animations › Animation
// Pane would: PowerPoint has no menu item, AppleScript command or Office.js call
// for it, and the ribbon shows that button only while the Animations tab is up.
// So: bring that tab up if it isn't, press the button, go back to the tab that
// was showing. All over Accessibility (AXPress), no mouse; the window needn't be
// in front. English UI only: the tab and the button are found by their labels.
enum AnimationPane {
  static func attr(_ e: AXUIElement, _ a: String) -> AnyObject? {
    var v: AnyObject?
    return AXUIElementCopyAttributeValue(e, a as CFString, &v) == .success ? v : nil
  }
  static func kids(_ e: AXUIElement) -> [AXUIElement] { (attr(e, kAXChildrenAttribute) as? [AXUIElement]) ?? [] }
  static func role(_ e: AXUIElement) -> String { attr(e, kAXRoleAttribute) as? String ?? "" }
  static func labels(_ e: AXUIElement) -> [String] {
    [kAXTitleAttribute, kAXDescriptionAttribute].compactMap { attr(e, $0) as? String }
  }

  static func find(_ e: AXUIElement, depth: Int, _ match: (AXUIElement) -> Bool) -> AXUIElement? {
    for k in kids(e) {
      if match(k) { return k }
      if depth > 1, let hit = find(k, depth: depth - 1, match) { return hit }
    }
    return nil
  }

  static var trusted: Bool {
    AXIsProcessTrustedWithOptions([kAXTrustedCheckOptionPrompt.takeUnretainedValue() as String: true] as CFDictionary)
  }

  // Returns what went wrong, or nil.
  static func toggle(pid: pid_t) -> String? {
    guard trusted else { return "no Accessibility permission yet (System Settings › Privacy & Security › Accessibility › font-bar)" }
    let app = AXUIElementCreateApplication(pid)
    guard let window = (attr(app, kAXFocusedWindowAttribute) ?? attr(app, kAXMainWindowAttribute)).map({ $0 as! AXUIElement }) else {
      return "no PowerPoint window"
    }
    guard let ribbon = find(window, depth: 2, { role($0) == "AXTabGroup" && labels($0).contains("ribbon") }) else {
      return "no ribbon in the front window"
    }
    let tabs = kids(ribbon).filter { role($0) == "AXRadioButton" }
    let current = tabs.first { (attr($0, kAXValueAttribute) as? Int) == 1 }
    guard let animations = tabs.first(where: { labels($0).contains("Animations") }) else {
      return "no Animations tab on the ribbon"
    }
    let switched = current.map { !CFEqual($0, animations) } ?? true
    if switched { AXUIElementPerformAction(animations, kAXPressAction as CFString) }
    defer { if switched, let current { AXUIElementPerformAction(current, kAXPressAction as CFString) } }
    // The tab's buttons are built when it first shows: wait for ours, ~1 s at most.
    for _ in 0..<25 {
      if let button = find(ribbon, depth: 4, { ["AXCheckBox", "AXButton"].contains(role($0)) && labels($0).contains("Animation Pane") }) {
        let rc = AXUIElementPerformAction(button, kAXPressAction as CFString)
        return rc == .success ? nil : "pressing Animation Pane failed (\(rc.rawValue))"
      }
      Thread.sleep(forTimeInterval: 0.04)
    }
    return "no Animation Pane button on the Animations tab"
  }
}

func log(_ message: String) {
  FileHandle.standardError.write("\(Date()) \(message)\n".data(using: .utf8)!)
}

final class BarPanel: NSPanel {
  override var canBecomeKey: Bool { true }
  override var canBecomeMain: Bool { false }
}

// The drop-down list never takes the keyboard: typing stays in the field.
final class ListPanel: NSPanel {
  override var canBecomeKey: Bool { false }
  override var canBecomeMain: Bool { false }
}

// Rows take the very first click, though their panel is never key.
final class ClickTable: NSTableView {
  override func acceptsFirstMouse(for event: NSEvent?) -> Bool { true }
}

// The field's look, drawn by hand: the system bezel's focus ring spills out of
// the 26 pt panel and gets cut into stray pixels. A soft rounded fill like
// PowerPoint's own boxes; an accent border only while editing.
final class FieldBox: NSView {
  var editing = false { didSet { needsDisplay = true } }
  override var wantsUpdateLayer: Bool { true }
  override init(frame: NSRect) {
    super.init(frame: frame)
    wantsLayer = true
    layer?.cornerRadius = 6
    layer?.cornerCurve = .continuous
  }
  required init?(coder: NSCoder) { fatalError() }
  override func updateLayer() {
    effectiveAppearance.performAsCurrentDrawingAppearance {
      let dark = effectiveAppearance.bestMatch(from: [.darkAqua, .aqua]) == .darkAqua
      layer?.backgroundColor = (dark ? NSColor.white.withAlphaComponent(0.09) : NSColor.black.withAlphaComponent(0.06)).cgColor
      layer?.borderColor = NSColor.controlAccentColor.cgColor
      layer?.borderWidth = editing ? 1.5 : 0
    }
  }
}

// A field that opens its list on click and selects all, ready to type over.
final class PickerField: NSTextField {
  var onClick: (() -> Void)?
  override func mouseDown(with event: NSEvent) {
    super.mouseDown(with: event)   // starts editing; returns at mouse up
    onClick?()
  }
}

// A list row: the item on the left; on the right, the selection's own text
// drawn in that row's font — to see how it would look before picking.
final class RowCell: NSTableCellView {
  let sampleField = NSTextField(labelWithString: "")
  override init(frame: NSRect) {
    super.init(frame: frame)
    let label = NSTextField(labelWithString: "")
    label.lineBreakMode = .byTruncatingTail
    label.setContentCompressionResistancePriority(.defaultLow, for: .horizontal)
    sampleField.lineBreakMode = .byTruncatingTail
    sampleField.textColor = .secondaryLabelColor
    sampleField.alignment = .right
    sampleField.setContentCompressionResistancePriority(.defaultHigh, for: .horizontal)
    for v in [label, sampleField] { v.translatesAutoresizingMaskIntoConstraints = false; addSubview(v) }
    textField = label
    NSLayoutConstraint.activate([
      label.leadingAnchor.constraint(equalTo: leadingAnchor, constant: 10),
      label.centerYAnchor.constraint(equalTo: centerYAnchor),
      sampleField.trailingAnchor.constraint(equalTo: trailingAnchor, constant: -10),
      sampleField.centerYAnchor.constraint(equalTo: centerYAnchor),
      sampleField.leadingAnchor.constraint(greaterThanOrEqualTo: label.trailingAnchor, constant: 12),
      sampleField.widthAnchor.constraint(lessThanOrEqualTo: widthAnchor, multiplier: 0.5),
    ])
  }
  required init?(coder: NSCoder) { fatalError() }
}

// Decoration only: clicks go through to the field under it.
final class Chevron: NSImageView {
  override func hitTest(_ point: NSPoint) -> NSView? { nil }
}

// Takes the very first click, though its panel is not key yet.
final class PaneButton: NSButton {
  override func acceptsFirstMouse(for event: NSEvent?) -> Bool { true }
}

func formatSize(_ s: Double) -> String {
  s == s.rounded() ? String(Int(s)) : String(s)
}

// A text field with a searchable drop-down: click → the whole list, current value
// highlighted; type → only the items containing it (those starting with it first);
// ↑/↓ move, Return or a click picks, Escape gives up.
final class Picker: NSObject, NSTextFieldDelegate, NSTableViewDataSource, NSTableViewDelegate {
  let box = FieldBox()
  let field = PickerField()
  let items: [String]
  let preview: Bool               // each font name drawn in its own font
  let baseListWidth: CGFloat
  var listWidth: CGFloat { sample.isEmpty ? baseListWidth : baseListWidth + 120 }
  // Text drawn on the right of each row, in that row's font (font list only).
  var sample = "" {
    didSet { if sample != oldValue && isOpen { table.reloadData(); place() } }
  }
  // Typed text that wins over the highlighted row (a size that isn't in the list).
  let typedValue: (String) -> String?
  var onPick: (String) -> Void = { _ in }
  var onCancel: () -> Void = {}
  private var shownItems: [String] = []
  let list = ListPanel(contentRect: NSRect(x: 0, y: 0, width: 200, height: 200), styleMask: [.nonactivatingPanel, .borderless],
                               backing: .buffered, defer: true)
  private let table = ClickTable()
  private let rowHeight: CGFloat
  private var fonts: [String: NSFont] = [:]

  init(items: [String], preview: Bool, listWidth: CGFloat, typedValue: @escaping (String) -> String? = { _ in nil }) {
    self.items = items
    self.preview = preview
    self.baseListWidth = listWidth
    self.typedValue = typedValue
    rowHeight = preview ? 26 : 22
    super.init()
    field.font = fieldFont
    field.isBezeled = false
    field.drawsBackground = false
    field.focusRingType = .none
    field.usesSingleLineMode = true
    field.lineBreakMode = .byTruncatingTail
    field.delegate = self
    field.onClick = { [weak self] in self?.open() }
    let chevron = Chevron(image: NSImage(systemSymbolName: "chevron.down", accessibilityDescription: nil)!)
    chevron.contentTintColor = .secondaryLabelColor
    chevron.symbolConfiguration = .init(pointSize: 10, weight: .semibold)
    chevron.translatesAutoresizingMaskIntoConstraints = false
    field.translatesAutoresizingMaskIntoConstraints = false
    box.addSubview(field)
    box.addSubview(chevron)
    NSLayoutConstraint.activate([
      chevron.trailingAnchor.constraint(equalTo: box.trailingAnchor, constant: -8),
      chevron.centerYAnchor.constraint(equalTo: box.centerYAnchor),
      field.leadingAnchor.constraint(equalTo: box.leadingAnchor, constant: 6),
      field.trailingAnchor.constraint(equalTo: chevron.leadingAnchor, constant: -4),
      field.centerYAnchor.constraint(equalTo: box.centerYAnchor),
    ])

    let column = NSTableColumn(identifier: .init("item"))
    table.addTableColumn(column)
    table.headerView = nil
    table.rowHeight = rowHeight
    table.intercellSpacing = .zero
    table.backgroundColor = .clear
    table.style = .inset
    table.dataSource = self
    table.delegate = self
    table.target = self
    table.action = #selector(rowClicked)
    let scroll = NSScrollView()
    scroll.documentView = table
    scroll.hasVerticalScroller = true
    scroll.drawsBackground = false
    scroll.autoresizingMask = [.width, .height]
    let background = NSVisualEffectView(frame: NSRect(x: 0, y: 0, width: 200, height: 200))
    background.material = .menu
    background.state = .active
    background.wantsLayer = true
    background.layer?.cornerRadius = 6
    background.layer?.masksToBounds = true
    background.autoresizingMask = [.width, .height]
    scroll.frame = background.bounds
    background.addSubview(scroll)
    list.contentView = background
    list.isOpaque = false
    list.backgroundColor = .clear
    list.hasShadow = true
    list.level = .popUpMenu
    list.hidesOnDeactivate = false
  }

  var isOpen: Bool { list.isVisible }

  func open() {
    guard field.isEnabled, !isOpen else { return }
    box.editing = true
    shownItems = items
    table.reloadData()
    field.currentEditor()?.selectAll(nil)
    place()
    if let i = items.firstIndex(where: { $0.caseInsensitiveCompare(field.stringValue) == .orderedSame }) {
      highlight(i, center: true)
    } else {
      table.deselectAll(nil)
      table.scrollRowToVisible(0)
    }
  }

  func close() {
    list.orderOut(nil)
    box.editing = false
  }

  private func place() {
    guard let window = field.window else { return }
    let anchor = window.convertToScreen(box.convert(box.bounds, to: nil))
    // The inset style pads the rows top and bottom: measure, don't multiply.
    table.layoutSubtreeIfNeeded()
    let rows = min(16, shownItems.count)
    let pad = shownItems.isEmpty ? 0 : table.rect(ofRow: 0).minY
    let height = rows == 0 ? rowHeight : table.rect(ofRow: rows - 1).maxY + pad
    var x = anchor.minX
    if let screen = window.screen, x + listWidth > screen.visibleFrame.maxX - 4 {
      x = screen.visibleFrame.maxX - 4 - listWidth
    }
    list.setFrame(NSRect(x: x, y: anchor.minY - height - 3, width: listWidth, height: height), display: true)
    if shownItems.isEmpty { list.orderOut(nil) } else { list.orderFront(nil) }
  }

  private func highlight(_ row: Int, center: Bool = false) {
    guard row >= 0, row < shownItems.count else { return }
    table.selectRowIndexes([row], byExtendingSelection: false)
    if center {
      let visible = Int(table.enclosingScrollView!.contentSize.height / rowHeight)
      table.scrollRowToVisible(min(shownItems.count - 1, row + visible / 2))
      table.scrollRowToVisible(max(0, row - visible / 2))
    } else {
      table.scrollRowToVisible(row)
    }
  }

  func controlTextDidChange(_ obj: Notification) {
    let q = field.stringValue.trimmingCharacters(in: .whitespaces).lowercased()
    if q.isEmpty {
      shownItems = items
    } else {
      let starts = items.filter { $0.lowercased().hasPrefix(q) }
      let contains = items.filter { !$0.lowercased().hasPrefix(q) && $0.lowercased().contains(q) }
      shownItems = starts + contains
    }
    table.reloadData()
    place()
    if shownItems.isEmpty { table.deselectAll(nil) } else { highlight(0) }
  }

  func control(_ control: NSControl, textView: NSTextView, doCommandBy selector: Selector) -> Bool {
    switch selector {
    case #selector(NSResponder.moveDown(_:)):
      if !isOpen { open() } else { highlight(min(shownItems.count - 1, table.selectedRow + 1)) }
    case #selector(NSResponder.moveUp(_:)):
      highlight(max(0, table.selectedRow - 1))
    case #selector(NSResponder.insertNewline(_:)):
      let typed = typedValue(field.stringValue)
      let row = table.selectedRow
      let value = typed ?? (isOpen && row >= 0 && row < shownItems.count ? shownItems[row] : field.stringValue)
      close()
      onPick(value)
    case #selector(NSResponder.cancelOperation(_:)):
      close()
      onCancel()
    default:
      return false
    }
    return true
  }

  @objc private func rowClicked() {
    let row = table.clickedRow
    guard row >= 0, row < shownItems.count else { return }
    close()
    onPick(shownItems[row])
  }

  func numberOfRows(in tableView: NSTableView) -> Int { shownItems.count }

  func tableView(_ tableView: NSTableView, viewFor tableColumn: NSTableColumn?, row: Int) -> NSView? {
    let id = NSUserInterfaceItemIdentifier("cell")
    let cell = tableView.makeView(withIdentifier: id, owner: nil) as? RowCell ?? {
      let cell = RowCell()
      cell.identifier = id
      return cell
    }()
    let item = shownItems[row]
    cell.textField?.stringValue = item
    cell.textField?.font = preview ? previewFont(item) : fieldFont
    let showSample = preview && !sample.isEmpty
    cell.sampleField.isHidden = !showSample
    if showSample {
      cell.sampleField.stringValue = sample
      // The real face even for symbol fonts: Wingdings shows what Wingdings would do.
      cell.sampleField.font = NSFontManager.shared.font(withFamily: item, traits: [], weight: 5, size: 15) ?? fieldFont
    }
    return cell
  }

  // The family in its own face; symbol fonts (Wingdings, Webdings…) can't spell
  // their own name, so those stay in the system font.
  private func previewFont(_ family: String) -> NSFont {
    if let font = fonts[family] { return font }
    var font = fieldFont
    if let f = NSFontManager.shared.font(withFamily: family, traits: [], weight: 5, size: 15),
       f.coveredCharacterSet.isSuperset(of: CharacterSet(charactersIn: family)) {
      font = f
    }
    fonts[family] = font
    return font
  }
}

// One hit of the slide search server (`GET /search?q=…&k=12`, best first).
struct SlideHit: Decodable {
  let deck: String      // "Architecture/Design Principles.pptx"
  let path: String
  let slide: Int
  let hidden: Bool?
  let thumb: String?
  let score: Double?
  let grade: Int?       // 3 strong, 2 maybe, 1 long shot
  let match: Double?    // 0–1, how well it matches

  var deckName: String { ((deck as NSString).lastPathComponent as NSString).deletingPathExtension }
  // An older server sends only `score`: the tiers are cut from it then.
  var tier: Int {
    if let grade { return max(1, min(3, grade)) }
    let s = score ?? 0
    return s >= 0.45 ? 3 : s >= 0.3 ? 2 : 1
  }
  var strength: Double { max(0, min(1, match ?? (score ?? 0) / 0.6)) }
}

// Slide thumbnails, decoded small and off the main thread, kept in memory.
final class Thumbnails {
  private let cache = NSCache<NSString, NSImage>()
  private let queue = DispatchQueue(label: "font-bar.thumbnails", qos: .userInitiated, attributes: .concurrent)
  private var asked = Set<String>()
  private(set) var loading = 0

  // The picture if it is in; otherwise nil now, and `arrived` once, when it is.
  func image(_ path: String, arrived: @escaping () -> Void) -> NSImage? {
    if let image = cache.object(forKey: path as NSString) { return image }
    guard asked.insert(path).inserted else { return nil }
    loading += 1
    queue.async {
      var image: NSImage?
      let options = [kCGImageSourceCreateThumbnailFromImageAlways: true, kCGImageSourceCreateThumbnailWithTransform: true,
                     kCGImageSourceThumbnailMaxPixelSize: 520] as CFDictionary
      if let source = CGImageSourceCreateWithURL(URL(fileURLWithPath: path) as CFURL, nil),
         let small = CGImageSourceCreateThumbnailAtIndex(source, 0, options) {
        image = NSImage(cgImage: small, size: NSSize(width: small.width, height: small.height))
      }
      DispatchQueue.main.async {
        self.loading -= 1
        if let image {
          self.cache.setObject(image, forKey: path as NSString)
          arrived()
        } else {
          self.asked.remove(path)   // not on disk yet: asked again at the next search
        }
      }
    }
    return nil
  }

  func forgetMisses() { asked = asked.filter { cache.object(forKey: $0 as NSString) != nil } }
}

// The found slides as a grid of thumbnails, in sections by how well they match
// — ●●● Strong, ●●○ Maybe, ●○○ Long shot; an empty section is left out. Under
// each picture only the deck and slide number; along its bottom edge a thin bar
// as long as the match is good. The long shots are dimmer. Drawn by hand: it is
// never first responder, so the keyboard stays in the search field.
final class SlideGrid: NSView {
  static let thumb = NSSize(width: 240, height: 135)
  static let gap: CGFloat = 14, side: CGFloat = 20, captionHeight: CGFloat = 18, headerHeight: CGFloat = 26
  static func width(columns: Int) -> CGFloat { CGFloat(columns) * thumb.width + CGFloat(columns - 1) * gap + 2 * side }

  struct Cell { let hit: SlideHit; let thumb: NSRect; let caption: NSRect }
  var columns = 4
  var onPick: (SlideHit) -> Void = { _ in }
  let thumbnails = Thumbnails()
  private(set) var cells: [Cell] = []
  private var headers: [(tier: Int, rect: NSRect)] = []
  private var rows: [[Int]] = []      // cell indices, row by row, across the sections
  private var note: String?
  private(set) var selected = 0
  private var hovered: Int? { didSet { if hovered != oldValue { needsDisplay = true } } }
  private(set) var contentHeight: CGFloat = 0

  override var isFlipped: Bool { true }
  override var acceptsFirstResponder: Bool { false }
  override func acceptsFirstMouse(for event: NSEvent?) -> Bool { true }

  static func color(_ tier: Int) -> NSColor { tier == 3 ? .systemGreen : tier == 2 ? .systemOrange : .systemGray }
  static func name(_ tier: Int) -> String { tier == 3 ? "Strong" : tier == 2 ? "Maybe" : "Long shot" }

  // A line of text instead of slides ("starting…", "nothing matches"), or nothing at all.
  func show(note: String?) {
    self.note = note
    cells = []; headers = []; rows = []
    contentHeight = note == nil ? 0 : 52
    finishLayout()
  }

  func show(_ hits: [SlideHit]) {
    note = nil
    cells = []; headers = []; rows = []
    thumbnails.forgetMisses()
    var y: CGFloat = 6
    for tier in [3, 2, 1] {
      let group = hits.filter { $0.tier == tier }
      if group.isEmpty { continue }
      headers.append((tier, NSRect(x: Self.side, y: y, width: bounds.width - 2 * Self.side, height: Self.headerHeight)))
      y += Self.headerHeight + 4
      for (i, hit) in group.enumerated() {
        let column = i % columns
        if column == 0 {
          if i > 0 { y += Self.thumb.height + Self.captionHeight + 12 }
          rows.append([])
        }
        let x = Self.side + CGFloat(column) * (Self.thumb.width + Self.gap)
        let thumb = NSRect(origin: NSPoint(x: x, y: y), size: Self.thumb)
        rows[rows.count - 1].append(cells.count)
        cells.append(Cell(hit: hit, thumb: thumb,
                          caption: NSRect(x: x + 1, y: thumb.maxY + 4, width: Self.thumb.width - 2, height: Self.captionHeight - 4)))
      }
      y += Self.thumb.height + Self.captionHeight + 10
    }
    contentHeight = y + 8
    selected = 0
    finishLayout()
  }

  private func finishLayout() {
    hovered = nil
    setFrameSize(NSSize(width: Self.width(columns: columns), height: contentHeight))
    needsDisplay = true
  }

  var selectedHit: SlideHit? { selected < cells.count ? cells[selected].hit : nil }

  // The arrow keys: sideways along the reading order, up and down to the row
  // above or below — the next section's when the section ends.
  func move(dx: Int, dy: Int) {
    guard !cells.isEmpty else { return }
    var target = selected
    if dx != 0 {
      target = max(0, min(cells.count - 1, selected + dx))
    } else if let row = rows.firstIndex(where: { $0.contains(selected) }) {
      let next = row + dy
      guard next >= 0, next < rows.count else { return }
      let column = rows[row].firstIndex(of: selected)!
      target = rows[next][min(column, rows[next].count - 1)]
    }
    selected = target
    needsDisplay = true
    scrollToVisible(cells[selected].thumb.insetBy(dx: -6, dy: -Self.headerHeight - 12))
  }

  // MARK: Mouse

  override func updateTrackingAreas() {
    trackingAreas.forEach(removeTrackingArea)
    addTrackingArea(NSTrackingArea(rect: .zero, options: [.mouseMoved, .mouseEnteredAndExited, .activeAlways, .inVisibleRect],
                                   owner: self))
  }
  private func cell(at event: NSEvent) -> Int? {
    let p = convert(event.locationInWindow, from: nil)
    return cells.firstIndex { $0.thumb.union($0.caption).contains(p) }
  }
  override func mouseMoved(with event: NSEvent) { hovered = cell(at: event) }
  override func mouseExited(with event: NSEvent) { hovered = nil }
  override func mouseDown(with event: NSEvent) {}   // the click is taken at mouse up
  override func mouseUp(with event: NSEvent) {
    if let i = cell(at: event) { onPick(cells[i].hit) }
  }

  // MARK: Drawing

  override func draw(_ dirtyRect: NSRect) {
    if let note {
      let text = NSAttributedString(string: note, attributes: [
        .font: NSFont.systemFont(ofSize: 15), .foregroundColor: NSColor.labelColor.withAlphaComponent(0.6)])
      text.draw(at: NSPoint(x: Self.side + 2, y: (contentHeight - text.size().height) / 2))
      return
    }
    for header in headers where header.rect.intersects(dirtyRect) { draw(header: header.tier, in: header.rect) }
    for (i, cell) in cells.enumerated() where cell.thumb.union(cell.caption).insetBy(dx: -6, dy: -6).intersects(dirtyRect) {
      draw(cell, selected: i == selected, hovered: i == hovered)
    }
  }

  // ●●○ Maybe: as many dots lit, in the tier's colour, as the tier is good.
  private func draw(header tier: Int, in rect: NSRect) {
    let dot: CGFloat = 7
    var x = rect.minX + 1
    for i in 0..<3 {
      (i < tier ? Self.color(tier) : NSColor.labelColor.withAlphaComponent(0.2)).setFill()
      NSBezierPath(ovalIn: NSRect(x: x, y: rect.midY - dot / 2, width: dot, height: dot)).fill()
      x += dot + 3
    }
    let label = NSAttributedString(string: Self.name(tier), attributes: [
      .font: NSFont.systemFont(ofSize: 11.5, weight: .semibold), .foregroundColor: NSColor.labelColor.withAlphaComponent(0.6), .kern: 0.2])
    label.draw(at: NSPoint(x: x + 5, y: rect.midY - label.size().height / 2))
  }

  private func draw(_ cell: Cell, selected: Bool, hovered: Bool) {
    let hit = cell.hit, rect = cell.thumb
    let dim: CGFloat = hit.tier == 1 && !selected && !hovered ? 0.7 : 1
    let dark = effectiveAppearance.bestMatch(from: [.darkAqua, .aqua]) == .darkAqua
    NSGraphicsContext.saveGraphicsState()
    NSBezierPath(roundedRect: rect, xRadius: 6, yRadius: 6).addClip()
    // The plate: what shows while the picture loads, when there is none, and beside a 4:3 slide.
    (dark ? NSColor.white.withAlphaComponent(0.08) : NSColor.black.withAlphaComponent(0.07)).setFill()
    rect.fill()
    let image = hit.thumb.flatMap { path in
      thumbnails.image(path) { [weak self] in self?.setNeedsDisplay(rect) }
    }
    if let image, image.size.width > 0, image.size.height > 0 {
      let scale = min(rect.width / image.size.width, rect.height / image.size.height)
      let size = NSSize(width: image.size.width * scale, height: image.size.height * scale)
      image.draw(in: NSRect(x: rect.midX - size.width / 2, y: rect.midY - size.height / 2, width: size.width, height: size.height),
                 from: .zero, operation: .sourceOver, fraction: dim, respectFlipped: true, hints: [.interpolation: NSImageInterpolation.high])
    }
    // The match bar, on a dark track so it reads on any slide.
    let track = NSRect(x: rect.minX, y: rect.maxY - 4, width: rect.width, height: 4)
    NSColor.black.withAlphaComponent(0.45).setFill()
    track.fill(using: .sourceOver)
    Self.color(hit.tier).withAlphaComponent(dim).setFill()
    NSRect(x: track.minX, y: track.minY, width: (track.width * hit.strength).rounded(), height: track.height).fill()
    NSGraphicsContext.restoreGraphicsState()

    let edge = NSBezierPath(roundedRect: rect.insetBy(dx: 0.25, dy: 0.25), xRadius: 6, yRadius: 6)
    edge.lineWidth = 0.5
    NSColor.separatorColor.setStroke()
    edge.stroke()
    if selected || hovered {
      let ring = NSBezierPath(roundedRect: rect.insetBy(dx: -3, dy: -3), xRadius: 8.5, yRadius: 8.5)
      ring.lineWidth = selected ? 3 : 2
      (selected ? NSColor.controlAccentColor : NSColor.labelColor.withAlphaComponent(0.35)).setStroke()
      ring.stroke()
    }

    // The only text: deck and slide number; the number survives a long deck name.
    let style = NSMutableParagraphStyle()
    style.lineBreakMode = .byTruncatingMiddle
    let color = NSColor.labelColor.withAlphaComponent(selected ? 1 : dim == 1 ? 0.72 : 0.5)
    let attributes: [NSAttributedString.Key: Any] = [.font: NSFont.systemFont(ofSize: 11), .foregroundColor: color, .paragraphStyle: style]
    var caption = cell.caption
    if hit.hidden == true, let eye = NSImage(systemSymbolName: "eye.slash", accessibilityDescription: "hidden")?
        .withSymbolConfiguration(NSImage.SymbolConfiguration(pointSize: 10, weight: .medium).applying(.init(paletteColors: [color]))) {
      eye.draw(in: NSRect(x: caption.minX, y: caption.midY - eye.size.height / 2, width: eye.size.width, height: eye.size.height),
               from: .zero, operation: .sourceOver, fraction: 1, respectFlipped: true, hints: nil)
      caption.origin.x += eye.size.width + 4
      caption.size.width -= eye.size.width + 4
    }
    NSAttributedString(string: "\(hit.deckName) #\(hit.slide)", attributes: attributes)
      .draw(with: caption, options: [.usesLineFragmentOrigin, .truncatesLastVisibleLine])
  }
}

final class FlippedView: NSView {
  override var isFlipped: Bool { true }
}

// 🔍 Find a slide in any deck — ⌘⌃3 from any app, or the 🔍 button in the title
// bar: a Spotlight-like panel on the screen the mouse is on, PowerPoint in front
// or not, running or not. It takes the keyboard without bringing this process
// forward (a non-activating panel). Type two characters or more → the best
// slides grow below the field as a grid of thumbnails; the arrows move, Return
// or a click opens that deck at that slide; ⌘⌃3 again, Escape or a click
// elsewhere puts it away.
final class SlideSpotlight: NSObject, NSTextFieldDelegate {
  static let fieldHeight: CGFloat = 60
  static let searching = "Searching…"
  let panel = BarPanel(contentRect: NSRect(x: 0, y: 0, width: SlideGrid.width(columns: 4), height: SlideSpotlight.fieldHeight),
                       styleMask: [.nonactivatingPanel, .borderless], backing: .buffered, defer: false)
  let field = NSTextField()
  let grid = SlideGrid()
  private let scroll = NSScrollView()
  private let separator = NSBox()
  private let script: PowerPointScript
  private let session: URLSession = {
    let config = URLSessionConfiguration.ephemeral
    config.timeoutIntervalForRequest = 20   // the first query after a start loads the model
    return URLSession(configuration: config)
  }()
  private var generation = 0              // only the answer to the latest query is shown
  private var request: URLSessionDataTask?
  private var debounce: DispatchWorkItem?
  private var top: CGFloat = 0            // the panel's upper edge stays put while the slides come and go
  private var room: CGFloat = 2000        // how far down the screen lets it grow
  private var closedAt = Date.distantPast
  private var hotKey: EventHotKeyRef?

  init(script: PowerPointScript) {
    self.script = script
    super.init()
    let background = NSVisualEffectView(frame: panel.contentView!.bounds)
    background.material = .menu
    background.blendingMode = .behindWindow
    background.state = .active
    background.wantsLayer = true
    background.layer?.cornerRadius = 16
    background.layer?.cornerCurve = .continuous
    background.layer?.masksToBounds = true

    let width = background.bounds.width, height = background.bounds.height
    let header = NSView(frame: NSRect(x: 0, y: height - Self.fieldHeight, width: width, height: Self.fieldHeight))
    header.autoresizingMask = [.width, .minYMargin]
    let icon = NSImageView(image: NSImage(systemSymbolName: "magnifyingglass", accessibilityDescription: nil)!
      .withSymbolConfiguration(.init(pointSize: 22, weight: .regular))!)
    icon.contentTintColor = .secondaryLabelColor
    field.font = .systemFont(ofSize: 24, weight: .light)
    field.isBezeled = false
    field.drawsBackground = false
    field.focusRingType = .none
    field.usesSingleLineMode = true
    field.lineBreakMode = .byTruncatingTail
    field.placeholderString = "Find a slide"
    field.delegate = self
    for v in [icon, field] as [NSView] { v.translatesAutoresizingMaskIntoConstraints = false; header.addSubview(v) }
    NSLayoutConstraint.activate([
      icon.centerXAnchor.constraint(equalTo: header.leadingAnchor, constant: 36),
      icon.centerYAnchor.constraint(equalTo: header.centerYAnchor),
      field.leadingAnchor.constraint(equalTo: header.leadingAnchor, constant: 62),
      field.trailingAnchor.constraint(equalTo: header.trailingAnchor, constant: -20),
      field.centerYAnchor.constraint(equalTo: header.centerYAnchor),
    ])
    separator.boxType = .separator
    separator.frame = NSRect(x: 0, y: height - Self.fieldHeight - 1, width: width, height: 1)
    separator.autoresizingMask = [.width, .minYMargin]
    separator.isHidden = true
    scroll.frame = NSRect(x: 0, y: 0, width: width, height: 0)
    scroll.autoresizingMask = [.width, .height]
    scroll.drawsBackground = false
    scroll.hasVerticalScroller = true
    scroll.autohidesScrollers = true
    scroll.scrollerStyle = .overlay
    let clip = FlippedClipView()
    clip.drawsBackground = false
    scroll.contentView = clip
    scroll.documentView = grid
    for v in [scroll, separator, header] as [NSView] { background.addSubview(v) }
    panel.contentView = background
    panel.isOpaque = false
    panel.backgroundColor = .clear
    panel.hasShadow = true
    panel.level = .modalPanel
    panel.hidesOnDeactivate = false
    panel.collectionBehavior = [.canJoinAllSpaces, .fullScreenAuxiliary, .ignoresCycle]
    panel.acceptsMouseMovedEvents = true

    grid.onPick = { [weak self] hit in self?.pick(hit) }
    NotificationCenter.default.addObserver(forName: NSWindow.didResignKeyNotification, object: panel, queue: .main) {
      [weak self] _ in self?.close()
    }
  }

  // Where it goes on a screen: centered, its field about a quarter down — the
  // slides need the room below; three columns when four don't fit.
  func place(on screen: NSRect?, columns: Int? = nil) {
    let columns = columns ?? (screen.map { $0.width >= SlideGrid.width(columns: 4) + 40 ? 4 : 3 } ?? 4)
    grid.columns = columns
    let width = SlideGrid.width(columns: columns)
    let origin = screen.map { NSPoint(x: ($0.midX - width / 2).rounded(), y: ($0.maxY - $0.height * 0.22).rounded()) }
      ?? NSPoint(x: -4000, y: 1500)
    top = origin.y
    room = screen.map { top - $0.minY - 24 } ?? 2000
    panel.setFrame(NSRect(x: origin.x, y: top - Self.fieldHeight, width: width, height: Self.fieldHeight), display: true)
  }

  // As tall as the field plus the slides, or as the screen leaves room for (the rest scrolls).
  private func fit() {
    let content = grid.contentHeight
    separator.isHidden = content == 0
    let height = min(room, Self.fieldHeight + (content == 0 ? 0 : content + 1))
    var frame = panel.frame
    frame.origin.y = top - height
    frame.size.height = height
    panel.setFrame(frame, display: true)
  }

  func toggle() { panel.isVisible ? close() : open() }

  // The 🔍 button: the click itself has just closed the panel if it was up — not open again.
  func toggleFromButton() {
    if Date().timeIntervalSince(closedAt) > 0.3 { toggle() }
  }

  func open() {
    let mouse = NSEvent.mouseLocation
    let screen = NSScreen.screens.first { $0.frame.contains(mouse) } ?? NSScreen.main
    place(on: screen?.visibleFrame)
    grid.show(note: nil)
    fit()
    panel.makeKeyAndOrderFront(nil)
    panel.makeFirstResponder(field)
    if !panel.isKeyWindow { log("slide search panel is up but did not get the keyboard") }
  }

  func close() {
    guard panel.isVisible else { return }
    closedAt = Date()
    panel.orderOut(nil)   // first: giving up the key window comes back here
    generation += 1
    request?.cancel(); request = nil
    debounce?.cancel(); debounce = nil
    field.stringValue = ""
    grid.show(note: nil)
  }

  private func pick(_ hit: SlideHit) {
    close()
    script.goTo(path: hit.path, slide: hit.slide) { ok, message in
      if !ok { log("goto: \(message)") }
      NSRunningApplication.runningApplications(withBundleIdentifier: powerPointBundle).first?.activate()
    }
  }

  // Every picture of the shown slides is in: the preview waits for this.
  var settled: Bool {
    request == nil && debounce == nil && grid.thumbnails.loading == 0
  }

  // MARK: Asking the server

  func controlTextDidChange(_ obj: Notification) { search() }

  // 150 ms after the last key; what an older query answers is dropped.
  func search() {
    generation += 1
    request?.cancel(); request = nil
    debounce?.cancel(); debounce = nil
    let query = field.stringValue.trimmingCharacters(in: .whitespaces)
    guard query.count >= 2 else { return show(note: nil) }
    let mine = generation
    let work = DispatchWorkItem { [weak self] in
      guard let self, mine == self.generation else { return }
      self.debounce = nil
      self.fetch(query, mine)
    }
    debounce = work
    DispatchQueue.main.asyncAfter(deadline: .now() + 0.15, execute: work)
  }

  private func fetch(_ query: String, _ mine: Int) {
    var url = URLComponents(string: slideSearchURL + "/search")!
    url.queryItems = [URLQueryItem(name: "q", value: query), URLQueryItem(name: "k", value: "12")]
    // "+" is a space to the server unless encoded.
    url.percentEncodedQuery = url.percentEncodedQuery?.replacingOccurrences(of: "+", with: "%2B")
    if grid.contentHeight == 0 { show(note: Self.searching) }
    let task = session.dataTask(with: url.url!) { [weak self] data, response, _ in
      let ok = (response as? HTTPURLResponse)?.statusCode == 200
      let hits = ok ? data.flatMap { try? JSONDecoder().decode([SlideHit].self, from: $0) } : nil
      DispatchQueue.main.async {
        guard let self, mine == self.generation else { return }
        self.request = nil
        if let hits {
          if hits.isEmpty { self.show(note: "No slide matches “\(query)”") } else { self.grid.show(hits); self.fit() }
        } else {
          // The server is down or still loading its index (connection refused
          // meanwhile): say so quietly, and ask again.
          self.show(note: "Slide search is starting…")
          DispatchQueue.main.asyncAfter(deadline: .now() + 1) { [weak self] in
            guard let self, mine == self.generation else { return }
            self.fetch(query, mine)
          }
        }
      }
    }
    request = task
    task.resume()
  }

  private func show(note: String?) {
    grid.show(note: note)
    fit()
  }

  // The arrows belong to the grid once there are slides; everything typed, to the field.
  func control(_ control: NSControl, textView: NSTextView, doCommandBy selector: Selector) -> Bool {
    switch selector {
    case #selector(NSResponder.moveLeft(_:)) where !grid.cells.isEmpty: grid.move(dx: -1, dy: 0)
    case #selector(NSResponder.moveRight(_:)) where !grid.cells.isEmpty: grid.move(dx: 1, dy: 0)
    case #selector(NSResponder.moveUp(_:)): grid.move(dx: 0, dy: -1)
    case #selector(NSResponder.moveDown(_:)): grid.move(dx: 0, dy: 1)
    case #selector(NSResponder.insertNewline(_:)):
      if let hit = grid.selectedHit { pick(hit) }   // nothing to open yet: Return waits for the slides
    case #selector(NSResponder.cancelOperation(_:)): close()
    default: return false
    }
    return true
  }

  // The hotkey, system-wide, over Carbon: no permission to ask for, and only this
  // very combination is taken from the other apps.
  func registerHotKey() {
    var handler = EventTypeSpec(eventClass: OSType(kEventClassKeyboard), eventKind: UInt32(kEventHotKeyPressed))
    let installed = InstallEventHandler(GetApplicationEventTarget(), { _, _, me in
      let spotlight = Unmanaged<SlideSpotlight>.fromOpaque(me!).takeUnretainedValue()
      DispatchQueue.main.async { spotlight.toggle() }
      return noErr
    }, 1, &handler, Unmanaged.passUnretained(self).toOpaque(), nil)
    let id = EventHotKeyID(signature: OSType(0x56_54_53_33) /* VTS3 */, id: 1)
    let registered = RegisterEventHotKey(UInt32(kVK_ANSI_3), UInt32(cmdKey | controlKey), id, GetApplicationEventTarget(), 0, &hotKey)
    if installed == noErr && registered == noErr {
      log("slide search hotkey ⌘⌃3 registered")
    } else {
      log("slide search hotkey ⌘⌃3 NOT registered (handler \(installed), hotkey \(registered)) — taken by another app?")
    }
  }
}

// The slides start at the top of the scroll view, not at its bottom.
final class FlippedClipView: NSClipView {
  override var isFlipped: Bool { true }
}

// `font-bar --preview DIR dark|light spotlight|spotlight3 [query]`: the ⌘⌃3 panel
// off screen (four columns, or three as on a narrow screen), with what the
// server answers to the query ("uber" if none), saved as DIR/spotlight.png.
func previewSpotlight(dir: String, columns: Int, query: String?) {
  let spotlight = SlideSpotlight(script: PowerPointScript())
  spotlight.place(on: nil, columns: columns)
  spotlight.grid.show(note: nil)
  spotlight.panel.orderFrontRegardless()
  spotlight.field.stringValue = query ?? "uber"
  spotlight.panel.makeFirstResponder(nil)   // else the text shows selected
  spotlight.search()
  let started = Date()
  func snap() {
    // The slides and their pictures come in when they come: wait for them, 30 s at most.
    if !spotlight.settled, Date().timeIntervalSince(started) < 30 {
      return DispatchQueue.main.asyncAfter(deadline: .now() + 0.1, execute: snap)
    }
    DispatchQueue.main.asyncAfter(deadline: .now() + 0.3) {
      if let view = spotlight.panel.contentView, let rep = view.bitmapImageRepForCachingDisplay(in: view.bounds) {
        view.cacheDisplay(in: view.bounds, to: rep)
        do { try rep.representation(using: .png, properties: [:])!.write(to: URL(fileURLWithPath: dir).appendingPathComponent("spotlight.png")) }
        catch { FileHandle.standardError.write("preview: \(error)\n".data(using: .utf8)!) }
      }
      exit(0)
    }
  }
  DispatchQueue.main.asyncAfter(deadline: .now() + 0.4, execute: snap)
}

final class FontBar: NSObject {
  let panel = BarPanel(contentRect: NSRect(x: 0, y: 0, width: barWidth, height: barHeight),
                       styleMask: [.nonactivatingPanel, .borderless], backing: .buffered, defer: false)
  let name = Picker(items: NSFontManager.shared.availableFontFamilies
                      .filter { !$0.hasPrefix(".") }
                      .sorted { $0.localizedCaseInsensitiveCompare($1) == .orderedAscending },
                    preview: true, listWidth: 280)
  let size = Picker(items: sizes.map(formatSize), preview: false, listWidth: 100) { text in
    // A typed number goes as typed, in or out of the list.
    Double(text.trimmingCharacters(in: .whitespaces).replacingOccurrences(of: ",", with: ".")).map(formatSize)
  }
  let powerPointScript = PowerPointScript()
  var shown: Selection?
  var timer: Timer?
  var reading = false
  var lastRead = Date.distantPast
  let paneBox = FieldBox()
  let paneButton = PaneButton()
  var toggling = false
  let searchBox = FieldBox()
  let searchButton = PaneButton()
  var onSearch: () -> Void = {}

  override init() {
    super.init()
    panel.isOpaque = false
    panel.backgroundColor = .clear
    panel.hasShadow = false
    panel.level = .floating
    panel.hidesOnDeactivate = false
    panel.collectionBehavior = [.fullScreenNone, .moveToActiveSpace, .ignoresCycle]

    name.field.toolTip = "Font of the selection (Victor Tools). Click, type to search, Return or click to apply."
    size.field.toolTip = "Font size of the selection (Victor Tools). Click, type a size, Return to apply."
    name.onPick = { [weak self] family in self?.send(name: family) }
    size.onPick = { [weak self] text in
      guard let value = Double(text.replacingOccurrences(of: ",", with: ".")), value >= 1, value <= 4000 else {
        self?.giveBackFocus(); return
      }
      self?.send(size: (value * 2).rounded() / 2)   // PowerPoint keeps half points
    }
    name.onCancel = { [weak self] in self?.giveBackFocus() }
    size.onCancel = { [weak self] in self?.giveBackFocus() }

    paneButton.image = animationPaneIcon()
    paneButton.isBordered = false
    paneButton.imagePosition = .imageOnly
    paneButton.toolTip = "Animation Pane (Victor Tools): opens or closes it, whatever ribbon tab is showing."
    paneButton.target = self
    paneButton.action = #selector(toggleAnimationPane)
    paneButton.translatesAutoresizingMaskIntoConstraints = false
    paneBox.addSubview(paneButton)
    NSLayoutConstraint.activate([
      paneButton.leadingAnchor.constraint(equalTo: paneBox.leadingAnchor),
      paneButton.trailingAnchor.constraint(equalTo: paneBox.trailingAnchor),
      paneButton.topAnchor.constraint(equalTo: paneBox.topAnchor),
      paneButton.bottomAnchor.constraint(equalTo: paneBox.bottomAnchor),
    ])

    searchButton.image = NSImage(systemSymbolName: "magnifyingglass", accessibilityDescription: "Find slide")?
      .withSymbolConfiguration(.init(pointSize: 13, weight: .medium))
    searchButton.contentTintColor = .secondaryLabelColor
    searchButton.isBordered = false
    searchButton.imagePosition = .imageOnly
    searchButton.toolTip = "Find slide (⌘⌃3)"
    searchButton.target = self
    searchButton.action = #selector(searchClicked)
    searchButton.translatesAutoresizingMaskIntoConstraints = false
    searchBox.addSubview(searchButton)
    NSLayoutConstraint.activate([
      searchButton.leadingAnchor.constraint(equalTo: searchBox.leadingAnchor),
      searchButton.trailingAnchor.constraint(equalTo: searchBox.trailingAnchor),
      searchButton.topAnchor.constraint(equalTo: searchBox.topAnchor),
      searchButton.bottomAnchor.constraint(equalTo: searchBox.bottomAnchor),
      searchBox.widthAnchor.constraint(equalToConstant: paneButtonWidth),
      searchBox.heightAnchor.constraint(equalToConstant: barHeight),
    ])

    let stack = NSStackView(views: [searchBox, paneBox, name.box, size.box])
    stack.spacing = 4
    stack.alignment = .centerY
    stack.frame = panel.contentView!.bounds
    stack.autoresizingMask = [.width, .height]
    NSLayoutConstraint.activate([
      name.box.widthAnchor.constraint(equalToConstant: 152),
      size.box.widthAnchor.constraint(equalToConstant: 72),
      paneBox.widthAnchor.constraint(equalToConstant: paneButtonWidth),
      paneBox.heightAnchor.constraint(equalToConstant: barHeight),
      name.box.heightAnchor.constraint(equalToConstant: barHeight),
      size.box.heightAnchor.constraint(equalToConstant: barHeight),
    ])
    panel.contentView!.addSubview(stack)
    // Nothing focused until clicked: otherwise the font name shows up selected.
    panel.initialFirstResponder = panel.contentView
    panel.makeFirstResponder(nil)

    // Clicking back on the slide: drop the lists and what was half typed.
    NotificationCenter.default.addObserver(forName: NSWindow.didResignKeyNotification, object: panel, queue: .main) {
      [weak self] _ in
      guard let self else { return }
      self.name.close()
      self.size.close()
      self.panel.makeFirstResponder(nil)
      self.show(self.shown)
    }
    NSWorkspace.shared.notificationCenter.addObserver(
      self, selector: #selector(appChanged), name: NSWorkspace.didActivateApplicationNotification, object: nil)
    // A click is what usually changes the selection: read it right after, not at
    // the next poll. Mouse events need no permission to watch (keys would).
    NSEvent.addGlobalMonitorForEvents(matching: [.leftMouseUp]) { [weak self] _ in
      DispatchQueue.main.asyncAfter(deadline: .now() + 0.12) { self?.readSelection() }
    }
    if !CommandLine.arguments.contains("--preview") {
      appChanged()
      readStdin()
    }
  }

  // MARK: Following PowerPoint's front window

  var powerPoint: NSRunningApplication? {
    NSWorkspace.shared.frontmostApplication.flatMap { $0.bundleIdentifier == powerPointBundle ? $0 : nil }
  }

  @objc func appChanged() {
    timer?.invalidate()
    timer = nil
    if powerPoint != nil {
      timer = Timer.scheduledTimer(withTimeInterval: 0.12, repeats: true) { [weak self] _ in self?.follow() }
      follow()
    } else if !panel.isKeyWindow {
      hide()
    }
  }

  func hide() {
    name.close()
    size.close()
    panel.orderOut(nil)
  }

  // The front PowerPoint window: its frame (Cocoa coordinates) and title, if readable.
  func frontWindow(pid: pid_t) -> (frame: NSRect, title: String?)? {
    guard let list = CGWindowListCopyWindowInfo([.optionOnScreenOnly, .excludeDesktopElements], kCGNullWindowID)
            as? [[String: Any]] else { return nil }
    for w in list {
      guard (w[kCGWindowOwnerPID as String] as? pid_t) == pid,
            (w[kCGWindowLayer as String] as? Int) == 0,
            let b = w[kCGWindowBounds as String] as? [String: CGFloat],
            let x = b["X"], let y = b["Y"], let width = b["Width"], let height = b["Height"] else { continue }
      if width < 500 || height < 300 { continue }   // Find box, dialogs, popovers
      let primaryHeight = NSScreen.screens.first?.frame.height ?? 0
      let frame = NSRect(x: x, y: primaryHeight - y - height, width: width, height: height)
      return (frame, w[kCGWindowName as String] as? String)
    }
    return nil
  }

  func follow() {
    guard let app = powerPoint, let (frame, _) = frontWindow(pid: app.processIdentifier) else {
      if !panel.isKeyWindow { hide() }
      return
    }
    // Slide show or full screen: no title bar to sit in.
    let fullScreen = NSScreen.screens.contains { $0.frame == frame }
    // Too narrow and the bar would sit on the centered title.
    let left = frame.maxX - rightInset - barWidth
    let tooNarrow = left < frame.midX + 190
    if fullScreen || tooNarrow {
      hide()
      return
    }
    let target = NSRect(x: left, y: frame.maxY - titleRowMiddle - barHeight / 2, width: barWidth, height: barHeight)
    if panel.frame != target { panel.setFrame(target, display: false) }
    if !panel.isVisible { panel.orderFrontRegardless(); readSelection() }
    // Typing or the ribbon's own boxes change the font without a click here: poll.
    if Date().timeIntervalSince(lastRead) > readEvery { readSelection() }
  }

  // Each read is ~10 Apple Events (~120 ms of PowerPoint's time): not faster than this.
  let readEvery: TimeInterval = 0.8

  func readSelection() {
    guard !reading, powerPoint != nil, panel.isVisible, !panel.isKeyWindow else { return }
    reading = true
    lastRead = Date()
    powerPointScript.read { [weak self] sel in
      guard let self else { return }
      self.reading = false
      self.lastRead = Date()
      if sel != self.shown || !self.panel.isKeyWindow { self.show(sel) }
    }
  }

  // MARK: Showing and editing

  // nil: nothing with text selected — the boxes stay empty and grey.
  func show(_ sel: Selection?) {
    shown = sel
    name.field.isEnabled = sel != nil
    size.field.isEnabled = sel != nil
    // Hints only when there's text selected (mixed fonts); nothing selected: blank boxes.
    name.field.placeholderString = sel == nil ? nil : "Font"
    size.field.placeholderString = sel == nil ? nil : "–"
    name.sample = sel?.sample ?? ""
    if panel.isKeyWindow { return }   // don't overwrite what's being typed
    let nameText = sel?.name ?? ""
    let sizeText = sel?.size.map(formatSize) ?? ""
    if name.field.stringValue != nameText { name.field.stringValue = nameText }
    if size.field.stringValue != sizeText { size.field.stringValue = sizeText }
  }

  func send(name family: String? = nil, size points: Double? = nil) {
    if shown != nil {
      powerPointScript.apply(name: family, size: points) { [weak self] in self?.readSelection() }
    }
    giveBackFocus()
  }

  @objc func toggleAnimationPane() {
    guard !toggling, let pid = NSRunningApplication.runningApplications(withBundleIdentifier: powerPointBundle)
            .first?.processIdentifier else { return }
    toggling = true
    giveBackFocus()
    DispatchQueue.global(qos: .userInitiated).async {
      let error = AnimationPane.toggle(pid: pid)
      if let error { log("animation pane: \(error)") }
      DispatchQueue.main.async { self.toggling = false }
    }
  }

  @objc func searchClicked() { onSearch() }

  // After Return/Escape/a pick, the keyboard goes back to the slide.
  func giveBackFocus() {
    panel.makeFirstResponder(nil)
    panel.resignKey()
    NSRunningApplication.runningApplications(withBundleIdentifier: powerPointBundle).first?.activate()
    show(shown)
  }

  // MARK: The server

  // Nothing comes in; the end of stdin means the server is gone.
  func readStdin() {
    FileHandle.standardInput.readabilityHandler = { handle in
      if handle.availableData.isEmpty { exit(0) }
    }
  }
}

// `font-bar --preview DIR dark|light [typed text]`: draws the bar off screen,
// list open, and saves bar.png + list.png in DIR — to iterate on the look
// without touching the mouse or PowerPoint.
func preview(_ bar: FontBar, dir: String, typed: String?) {
  bar.panel.setFrame(NSRect(x: -3000, y: 200, width: barWidth, height: barHeight), display: true)
  // `typed` = "empty": nothing with text selected.
  bar.show(typed == "empty" ? nil : Selection(name: "Calibri", size: 28, sample: "Token ROI"))
  bar.panel.orderFrontRegardless()
  // `typed` = "size" opens the size list instead.
  let picker = typed == "size" ? bar.size : bar.name
  picker.open()
  if let typed, typed != "size", typed != "empty" {
    picker.field.stringValue = typed
    picker.controlTextDidChange(Notification(name: NSControl.textDidChangeNotification))
  }
  DispatchQueue.main.asyncAfter(deadline: .now() + 0.6) {
    for (window, file) in [(bar.panel as NSWindow, "bar.png"), (picker.list as NSWindow, "list.png")] {
      guard let view = window.contentView,
            let rep = view.bitmapImageRepForCachingDisplay(in: view.bounds) else {
        FileHandle.standardError.write("preview: \(file) not drawn (visible: \(window.isVisible))\n".data(using: .utf8)!)
        continue
      }
      view.cacheDisplay(in: view.bounds, to: rep)
      let png = rep.representation(using: .png, properties: [:])!
      do { try png.write(to: URL(fileURLWithPath: dir).appendingPathComponent(file)) }
      catch { FileHandle.standardError.write("preview: \(error)\n".data(using: .utf8)!) }
    }
    exit(0)
  }
}

// Office keeps its own fonts (Calibri, Aptos, Consolas…) inside its bundle, out
// of the system's sight: register them for this process, so they are listed —
// and drawn in their own face — like in PowerPoint's Font box.
func registerOfficeFonts() {
  let dir = URL(fileURLWithPath: "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts")
  let urls = (try? FileManager.default.contentsOfDirectory(at: dir, includingPropertiesForKeys: nil)) ?? []
  let fonts = urls.filter { ["ttf", "otf", "ttc"].contains($0.pathExtension.lowercased()) }
  CTFontManagerRegisterFontURLs(fonts as CFArray, .process, true, nil)
}

// Started by node (server.js), macOS would ask *node* for the Automation
// permission — and a background node never gets the prompt, only a silent "not
// authorized". So the bar first replaces itself (same pid, same stdin) with a
// copy that answers for itself, as `font-bar` (Info.plist inside the binary).
@_silgen_name("responsibility_spawnattrs_setdisclaim")
func responsibility_spawnattrs_setdisclaim(_ attr: UnsafeMutablePointer<posix_spawnattr_t?>, _ disclaim: Int32) -> Int32

func disclaimResponsibility() {
  guard ProcessInfo.processInfo.environment["FONT_BAR_DISCLAIMED"] == nil else { return }
  setenv("FONT_BAR_DISCLAIMED", "1", 1)
  var attr: posix_spawnattr_t?
  posix_spawnattr_init(&attr)
  posix_spawnattr_setflags(&attr, Int16(POSIX_SPAWN_SETEXEC))
  let disclaimed = responsibility_spawnattrs_setdisclaim(&attr, 1)
  if disclaimed != 0 { log("responsibility_spawnattrs_setdisclaim: \(disclaimed)") }
  let argv = CommandLine.unsafeArgv
  var pid: pid_t = 0
  let rc = posix_spawn(&pid, Bundle.main.executablePath ?? CommandLine.arguments[0], nil, &attr, argv, environ)
  log("could not disclaim responsibility (\(rc)), going on as node's")   // SETEXEC returns only on failure
}

let args = CommandLine.arguments
// `font-bar --animation-pane`: toggles the Animation Pane once and exits — run
// from a terminal, under the terminal's own Accessibility permission.
if args.contains("--animation-pane") {
  guard let pid = NSRunningApplication.runningApplications(withBundleIdentifier: powerPointBundle).first?.processIdentifier
  else { print("PowerPoint is not running"); exit(1) }
  let error = AnimationPane.toggle(pid: pid)
  print(error ?? "toggled")
  exit(error == nil ? 0 : 1)
}
disclaimResponsibility()
registerOfficeFonts()
let app = NSApplication.shared
app.setActivationPolicy(.accessory)
if let i = args.firstIndex(of: "--preview") {
  app.appearance = NSAppearance(named: args.count > i + 2 && args[i + 2] == "light" ? .aqua : .darkAqua)
}
// `font-bar --probe`: prints what it reads from PowerPoint once, and exits.
if args.contains("--probe") {
  PowerPointScript().read { sel in print(sel.map { "\($0)" } ?? "nothing with text selected"); exit(0) }
  app.run()
}
// `font-bar --goto DECK.pptx N`: opens the deck at slide N the way a picked
// search result does, says where it landed, and exits.
if let i = args.firstIndex(of: "--goto") {
  guard args.count > i + 2, let slide = Int(args[i + 2]), slide >= 1 else { print("usage: font-bar --goto DECK.pptx N"); exit(2) }
  PowerPointScript().goTo(path: (args[i + 1] as NSString).expandingTildeInPath, slide: slide) { ok, message in
    print(message)
    exit(ok ? 0 : 1)
  }
  app.run()
}
if let i = args.firstIndex(of: "--preview"), args.count > i + 3, args[i + 3].hasPrefix("spotlight") {
  previewSpotlight(dir: args[i + 1], columns: args[i + 3] == "spotlight3" ? 3 : 4, query: args.count > i + 4 ? args[i + 4] : nil)
  app.run()
}
let bar = FontBar()
// ⌘⌃3 and the bar's 🔍 button: the slide search panel.
if !args.contains("--preview") {
  let spotlight = SlideSpotlight(script: bar.powerPointScript)
  spotlight.registerHotKey()
  bar.onSearch = { spotlight.toggleFromButton() }
}
if let i = args.firstIndex(of: "--preview") {
  DispatchQueue.main.async { preview(bar, dir: args[i + 1], typed: args.count > i + 3 ? args[i + 3] : nil) }
}
app.run()
