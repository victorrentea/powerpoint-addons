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
// Leftmost, a 🔍 box finds a slide in any deck: what is typed goes to the slide
// search server (127.0.0.1:55131), the hits drop down with their thumbnails, and
// the picked one is opened in PowerPoint, at that slide. ⌘⌃3, from any app, puts
// the same search in the middle of the screen, PowerPoint running or not.
import AppKit
import Carbon.HIToolbox

let powerPointBundle = "com.microsoft.Powerpoint"
let paneButtonWidth: CGFloat = 30
// The 🔍 box: wide when the title bar has room for it; otherwise just the icon,
// which grows to the wide box (over the deck's name) while it is being typed in.
let searchWidth: CGFloat = 150
let searchIconWidth: CGFloat = 30
let fontBoxesWidth: CGFloat = 228 + paneButtonWidth + 4
func barWidth(search: CGFloat) -> CGFloat { fontBoxesWidth + 4 + search }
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
  var plain = false   // no fill, no border: the floating search panel is the box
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
      layer?.borderWidth = editing && !plain ? 1.5 : 0
      if plain { layer?.backgroundColor = nil }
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

// The look of a drop-down list, the same for fonts, sizes and slides: one column
// of inset rows on the menu material, rounded, floating above everything.
func fitDropDown(_ list: NSPanel, table: NSTableView) {
  table.addTableColumn(NSTableColumn(identifier: .init("item")))
  table.headerView = nil
  table.intercellSpacing = .zero
  table.backgroundColor = .clear
  table.style = .inset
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

    table.rowHeight = rowHeight
    table.dataSource = self
    table.delegate = self
    table.target = self
    table.action = #selector(rowClicked)
    fitDropDown(list, table: table)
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

// One hit of the slide search server (`GET /search?q=…&k=8`, best first).
struct SlideHit: Decodable {
  let deck: String      // "Architecture/Design Principles.pptx"
  let path: String
  let slide: Int
  let title: String?
  let text: String?
  let desc: String?
  let hidden: Bool?
  let thumb: String?

  var deckName: String { ((deck as NSString).lastPathComponent as NSString).deletingPathExtension }
  private var lines: [String] {
    (text ?? "").components(separatedBy: .newlines).map { $0.trimmingCharacters(in: .whitespaces) }.filter { !$0.isEmpty }
  }
  private var hasTitle: Bool { !(title ?? "").trimmingCharacters(in: .whitespacesAndNewlines).isEmpty }
  // The slide's title, else its first line of text, else what the AI saw on it.
  var heading: String {
    if hasTitle { return title!.trimmingCharacters(in: .whitespacesAndNewlines) }
    return lines.first ?? (desc.flatMap { $0.isEmpty ? nil : $0 } ?? "Slide \(slide)")
  }
  // The rest of its text on one line, else the AI's description.
  var snippet: String {
    var rest = lines
    // The text starts with the title, or its first line stands in for it: not twice.
    if let first = rest.first, first.hasPrefix(heading) {
      rest[0] = String(first.dropFirst(heading.count)).trimmingCharacters(in: .whitespaces)
      if rest[0].isEmpty { rest.removeFirst() }
    }
    let joined = rest.joined(separator: "  ·  ")
    if !joined.isEmpty { return joined }
    let d = (desc ?? "").trimmingCharacters(in: .whitespacesAndNewlines)
    return d == heading ? "" : d
  }
}

// Slide thumbnails, decoded small and off the main thread, kept in memory.
final class Thumbnails {
  private let cache = NSCache<NSString, NSImage>()
  private let queue = DispatchQueue(label: "font-bar.thumbnails", qos: .userInitiated, attributes: .concurrent)
  private(set) var loading = 0

  func cached(_ path: String) -> NSImage? { cache.object(forKey: path as NSString) }

  func load(_ path: String, then done: @escaping (NSImage?) -> Void) {
    loading += 1
    queue.async {
      var image: NSImage?
      let options = [kCGImageSourceCreateThumbnailFromImageAlways: true, kCGImageSourceCreateThumbnailWithTransform: true,
                     kCGImageSourceThumbnailMaxPixelSize: 480] as CFDictionary
      if let source = CGImageSourceCreateWithURL(URL(fileURLWithPath: path) as CFURL, nil),
         let small = CGImageSourceCreateThumbnailAtIndex(source, 0, options) {
        image = NSImage(cgImage: small, size: NSSize(width: small.width, height: small.height))
      }
      DispatchQueue.main.async {
        self.loading -= 1
        if let image { self.cache.setObject(image, forKey: path as NSString) }
        done(image)
      }
    }
  }
}

// The slide's picture, 16:9; a neutral plate while it loads or when there is none.
final class ThumbView: NSView {
  var image: NSImage? { didSet { needsDisplay = true } }
  override var wantsUpdateLayer: Bool { true }
  override init(frame: NSRect) {
    super.init(frame: frame)
    wantsLayer = true
    layer?.cornerRadius = 4
    layer?.masksToBounds = true
    layer?.borderWidth = 0.5
    layer?.contentsGravity = .resizeAspectFill
  }
  required init?(coder: NSCoder) { fatalError() }
  override func updateLayer() {
    effectiveAppearance.performAsCurrentDrawingAppearance {
      let dark = effectiveAppearance.bestMatch(from: [.darkAqua, .aqua]) == .darkAqua
      layer?.backgroundColor = (dark ? NSColor.white.withAlphaComponent(0.08) : NSColor.black.withAlphaComponent(0.06)).cgColor
      layer?.borderColor = NSColor.separatorColor.cgColor
    }
    layer?.contents = image
  }
}

// A slide in the search list: its picture; right of it the title, the deck and
// slide number (and a mark if the slide is hidden), a dim snippet of its text.
final class SlideCell: NSTableCellView {
  static let thumbSize = NSSize(width: 160, height: 90)
  static let height: CGFloat = thumbSize.height + 10
  let thumb = ThumbView()
  let title = NSTextField(labelWithString: "")
  let deck = NSTextField(labelWithString: "")
  let snippet = NSTextField(labelWithString: "")
  var thumbPath: String?

  override init(frame: NSRect) {
    super.init(frame: frame)
    title.font = .systemFont(ofSize: 13, weight: .semibold)
    title.lineBreakMode = .byTruncatingTail
    deck.font = .systemFont(ofSize: 11)
    deck.textColor = .secondaryLabelColor
    deck.lineBreakMode = .byTruncatingMiddle
    snippet.font = .systemFont(ofSize: 11)
    snippet.textColor = .tertiaryLabelColor
    snippet.lineBreakMode = .byTruncatingTail
    let texts = NSStackView(views: [title, deck, snippet])
    texts.orientation = .vertical
    texts.alignment = .leading
    texts.spacing = 3
    for v in [thumb, texts] as [NSView] { v.translatesAutoresizingMaskIntoConstraints = false; addSubview(v) }
    for v in [title, deck, snippet] { v.setContentCompressionResistancePriority(.defaultLow, for: .horizontal) }
    NSLayoutConstraint.activate([
      thumb.leadingAnchor.constraint(equalTo: leadingAnchor, constant: 6),
      thumb.centerYAnchor.constraint(equalTo: centerYAnchor),
      thumb.widthAnchor.constraint(equalToConstant: Self.thumbSize.width),
      thumb.heightAnchor.constraint(equalToConstant: Self.thumbSize.height),
      texts.leadingAnchor.constraint(equalTo: thumb.trailingAnchor, constant: 12),
      texts.trailingAnchor.constraint(equalTo: trailingAnchor, constant: -8),
      texts.centerYAnchor.constraint(equalTo: centerYAnchor),
    ])
  }
  required init?(coder: NSCoder) { fatalError() }

  func show(_ hit: SlideHit) {
    title.stringValue = hit.heading
    let line = NSMutableAttributedString(string: "\(hit.deckName)  #\(hit.slide)")
    if hit.hidden == true, let eye = NSImage(systemSymbolName: "eye.slash", accessibilityDescription: "hidden")?
        .withSymbolConfiguration(.init(pointSize: 10, weight: .medium)) {
      let mark = NSTextAttachment()
      mark.image = eye
      line.append(NSAttributedString(string: "   "))
      line.append(NSAttributedString(attachment: mark))
      line.append(NSAttributedString(string: " hidden"))
    }
    deck.attributedStringValue = line
    snippet.stringValue = hit.snippet
    snippet.isHidden = hit.snippet.isEmpty
  }
}

// 🔍 Find a slide in any deck: type two characters or more → the best matching
// slides drop down, thumbnails first; ↑/↓ move, Return or a click opens that deck
// at that slide, Escape gives up. Same field, list and keys as the font boxes.
final class SlideSearch: NSObject, NSTextFieldDelegate, NSTableViewDataSource, NSTableViewDelegate {
  enum Row { case hit(SlideHit), note(String) }
  let box = FieldBox()
  let field = PickerField()
  let icon = PaneButton()
  let list = ListPanel(contentRect: NSRect(x: 0, y: 0, width: 560, height: 200), styleMask: [.nonactivatingPanel, .borderless],
                       backing: .buffered, defer: true)
  let listWidth: CGFloat = 560
  var onPick: (SlideHit) -> Void = { _ in }
  var onCancel: () -> Void = {}
  var onFocus: () -> Void = {}            // the icon was clicked: make room and take the keyboard
  private let table = ClickTable()
  private var rows: [Row] = []
  private let thumbnails = Thumbnails()
  private let session: URLSession = {
    let config = URLSessionConfiguration.ephemeral
    config.timeoutIntervalForRequest = 20   // the first query after a start loads the model
    return URLSession(configuration: config)
  }()
  private var generation = 0              // only the answer to the latest query is shown
  private var request: URLSessionDataTask?
  private var debounce: DispatchWorkItem?

  // `large`: the floating panel's field (⌘⌃3) — bigger type, and the list hangs
  // from the whole panel, not from the box inside it.
  init(large: Bool = false) {
    super.init()
    box.plain = large
    field.font = large ? .systemFont(ofSize: 20) : fieldFont
    field.isBezeled = false
    field.drawsBackground = false
    field.focusRingType = .none
    field.usesSingleLineMode = true
    field.lineBreakMode = .byTruncatingTail
    field.placeholderString = large ? "Find a slide in any deck" : "Find slide"
    field.delegate = self
    field.onClick = { [weak self] in self?.box.editing = true; self?.search() }
    icon.image = NSImage(systemSymbolName: "magnifyingglass", accessibilityDescription: "Find slide")?
      .withSymbolConfiguration(.init(pointSize: large ? 19 : 13, weight: .medium))
    icon.contentTintColor = .secondaryLabelColor
    icon.isBordered = false
    icon.imagePosition = .imageOnly
    icon.target = self
    icon.action = #selector(iconClicked)
    for v in [icon, field] as [NSView] { v.translatesAutoresizingMaskIntoConstraints = false; box.addSubview(v) }
    let fieldTrailing = field.trailingAnchor.constraint(equalTo: box.trailingAnchor, constant: -6)
    fieldTrailing.priority = .defaultHigh   // the box shrinks to its icon
    NSLayoutConstraint.activate([
      icon.leadingAnchor.constraint(equalTo: box.leadingAnchor),
      icon.widthAnchor.constraint(equalToConstant: large ? 46 : searchIconWidth),
      icon.topAnchor.constraint(equalTo: box.topAnchor),
      icon.bottomAnchor.constraint(equalTo: box.bottomAnchor),
      field.leadingAnchor.constraint(equalTo: icon.trailingAnchor, constant: -3),
      fieldTrailing,
      field.centerYAnchor.constraint(equalTo: box.centerYAnchor),
    ])
    table.dataSource = self
    table.delegate = self
    table.target = self
    table.action = #selector(rowClicked)
    fitDropDown(list, table: table)
  }

  var isOpen: Bool { list.isVisible }
  // Typing in it, or its list is up: it keeps its room in the title bar.
  var isActive: Bool { box.editing }
  // Every picture of the shown hits is in: the preview waits for this.
  var settled: Bool {
    guard request == nil, debounce == nil, thumbnails.loading == 0 else { return false }
    if case .note(let text) = rows.first, text == Self.searching { return false }
    return !rows.isEmpty
  }
  static let searching = "Searching…"

  @objc private func iconClicked() { onFocus() }

  // Empties the box and takes the list down.
  func close() {
    generation += 1
    request?.cancel(); request = nil
    debounce?.cancel(); debounce = nil
    rows = []
    list.orderOut(nil)
    box.editing = false
    if !field.stringValue.isEmpty { field.stringValue = "" }
  }

  func controlTextDidChange(_ obj: Notification) { search() }

  // Tab, or a click in another box: the search is over.
  func controlTextDidEndEditing(_ obj: Notification) { close() }

  // 150 ms after the last key; what an older query answers is dropped.
  func search() {
    generation += 1
    request?.cancel(); request = nil
    debounce?.cancel(); debounce = nil
    let query = field.stringValue.trimmingCharacters(in: .whitespaces)
    guard query.count >= 2 else { return show([]) }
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
    url.queryItems = [URLQueryItem(name: "q", value: query), URLQueryItem(name: "k", value: "8")]
    // "+" is a space to the server unless encoded.
    url.percentEncodedQuery = url.percentEncodedQuery?.replacingOccurrences(of: "+", with: "%2B")
    if rows.isEmpty { show([.note(Self.searching)]) }
    let task = session.dataTask(with: url.url!) { [weak self] data, response, _ in
      let ok = (response as? HTTPURLResponse)?.statusCode == 200
      let hits = ok ? data.flatMap { try? JSONDecoder().decode([SlideHit].self, from: $0) } : nil
      DispatchQueue.main.async {
        guard let self, mine == self.generation else { return }
        self.request = nil
        if let hits {
          self.show(hits.isEmpty ? [.note("No slide matches “\(query)”")] : hits.map { .hit($0) })
        } else {
          // The server is down or still loading its index (connection refused
          // meanwhile): say so quietly, and ask again.
          self.show([.note("Slide search is starting…")])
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

  private func show(_ new: [Row]) {
    rows = new
    table.reloadData()
    place()
    if case .hit = rows.first {
      table.selectRowIndexes([0], byExtendingSelection: false)
      table.scrollRowToVisible(0)
    } else {
      table.deselectAll(nil)
    }
  }

  // Under the box, as tall as its rows — or as the screen leaves room for, the
  // rest scrolls — and inside the screen sideways.
  private func place() {
    guard let window = field.window, !rows.isEmpty else { list.orderOut(nil); return }
    let anchor = box.plain ? window.frame : window.convertToScreen(box.convert(box.bounds, to: nil))
    table.layoutSubtreeIfNeeded()
    var height = table.rect(ofRow: rows.count - 1).maxY + table.rect(ofRow: 0).minY
    var x = anchor.minX
    if let screen = window.screen?.visibleFrame {
      x = max(screen.minX + 4, min(x, screen.maxX - 4 - listWidth))
      height = min(height, anchor.minY - 3 - screen.minY - 8)
    }
    list.setFrame(NSRect(x: x, y: anchor.minY - height - 3, width: listWidth, height: height), display: true)
    list.orderFront(nil)
  }

  private func highlight(_ row: Int) {
    guard row >= 0, row < rows.count, case .hit = rows[row] else { return }
    table.selectRowIndexes([row], byExtendingSelection: false)
    table.scrollRowToVisible(row)
  }

  private func pick(_ row: Int) {
    guard row >= 0, row < rows.count, case .hit(let hit) = rows[row] else { return }
    close()
    onPick(hit)
  }

  func control(_ control: NSControl, textView: NSTextView, doCommandBy selector: Selector) -> Bool {
    switch selector {
    case #selector(NSResponder.moveDown(_:)):
      highlight(min(rows.count - 1, table.selectedRow + 1))
    case #selector(NSResponder.moveUp(_:)):
      highlight(max(0, table.selectedRow - 1))
    case #selector(NSResponder.insertNewline(_:)):
      pick(table.selectedRow)   // nothing to open yet: Return waits for the hits
    case #selector(NSResponder.cancelOperation(_:)):
      close()
      onCancel()
    default:
      return false
    }
    return true
  }

  @objc private func rowClicked() { pick(table.clickedRow) }

  func numberOfRows(in tableView: NSTableView) -> Int { rows.count }

  func tableView(_ tableView: NSTableView, heightOfRow row: Int) -> CGFloat {
    if case .hit = rows[row] { return SlideCell.height }
    return 30
  }

  func tableView(_ tableView: NSTableView, shouldSelectRow row: Int) -> Bool {
    if case .hit = rows[row] { return true }
    return false
  }

  func tableView(_ tableView: NSTableView, viewFor tableColumn: NSTableColumn?, row: Int) -> NSView? {
    switch rows[row] {
    case .note(let text):
      let id = NSUserInterfaceItemIdentifier("note")
      let cell = tableView.makeView(withIdentifier: id, owner: nil) as? RowCell ?? {
        let cell = RowCell()
        cell.identifier = id
        cell.sampleField.isHidden = true
        cell.textField?.font = .systemFont(ofSize: 13)
        cell.textField?.textColor = .secondaryLabelColor
        return cell
      }()
      cell.textField?.stringValue = text
      return cell
    case .hit(let hit):
      let id = NSUserInterfaceItemIdentifier("slide")
      let cell = tableView.makeView(withIdentifier: id, owner: nil) as? SlideCell ?? {
        let cell = SlideCell()
        cell.identifier = id
        return cell
      }()
      cell.show(hit)
      cell.thumbPath = hit.thumb
      cell.thumb.image = hit.thumb.flatMap(thumbnails.cached)
      if let path = hit.thumb, cell.thumb.image == nil {
        thumbnails.load(path) { [weak cell] image in
          if let cell, cell.thumbPath == path { cell.thumb.image = image }   // the cell may show another slide by now
        }
      }
      return cell
    }
  }
}

// ⌘⌃3, anywhere: the slide search as a floating panel in the middle of the
// screen the mouse is on, Spotlight-like — PowerPoint in front or not, running
// or not. It takes the keyboard without bringing this process forward (a
// non-activating panel); ⌘⌃3 again, Escape or a click elsewhere puts it away.
// A picked slide opens like from the title bar's box, and PowerPoint comes up.
final class SlideSpotlight: NSObject {
  static let size = NSSize(width: 560, height: 48)
  let panel = BarPanel(contentRect: NSRect(origin: .zero, size: SlideSpotlight.size),
                       styleMask: [.nonactivatingPanel, .borderless], backing: .buffered, defer: false)
  let search = SlideSearch(large: true)
  private var hotKey: EventHotKeyRef?

  init(script: PowerPointScript) {
    super.init()
    let background = NSVisualEffectView(frame: NSRect(origin: .zero, size: Self.size))
    background.material = .menu
    background.state = .active
    background.wantsLayer = true
    background.layer?.cornerRadius = 10
    background.layer?.cornerCurve = .continuous
    background.layer?.masksToBounds = true
    search.box.frame = background.bounds
    search.box.autoresizingMask = [.width, .height]
    background.addSubview(search.box)
    panel.contentView = background
    panel.isOpaque = false
    panel.backgroundColor = .clear
    panel.hasShadow = true
    panel.level = .modalPanel
    panel.hidesOnDeactivate = false
    panel.collectionBehavior = [.canJoinAllSpaces, .fullScreenAuxiliary, .ignoresCycle]
    search.list.collectionBehavior = [.canJoinAllSpaces, .fullScreenAuxiliary, .ignoresCycle]
    search.onFocus = { [weak self] in
      guard let self else { return }
      self.panel.makeFirstResponder(self.search.field)
    }
    search.onCancel = { [weak self] in self?.close() }
    search.onPick = { [weak self] hit in
      self?.close()
      script.goTo(path: hit.path, slide: hit.slide) { ok, message in
        if !ok { log("goto: \(message)") }
        NSRunningApplication.runningApplications(withBundleIdentifier: powerPointBundle).first?.activate()
      }
    }
    NotificationCenter.default.addObserver(forName: NSWindow.didResignKeyNotification, object: panel, queue: .main) {
      [weak self] _ in self?.close()
    }
  }

  // Where it goes on a screen: centered, in the upper part — the list needs the room below.
  static func frame(on screen: NSRect) -> NSRect {
    NSRect(x: (screen.midX - size.width / 2).rounded(), y: (screen.maxY - screen.height * 0.1 - size.height).rounded(),
           width: size.width, height: size.height)
  }

  func toggle() { panel.isVisible ? close() : open() }

  func open() {
    let mouse = NSEvent.mouseLocation
    let screen = NSScreen.screens.first { $0.frame.contains(mouse) } ?? NSScreen.main
    if let screen { panel.setFrame(Self.frame(on: screen.visibleFrame), display: true) }
    search.box.editing = true
    panel.makeKeyAndOrderFront(nil)
    panel.makeFirstResponder(search.field)
    if !panel.isKeyWindow { log("slide search panel is up but did not get the keyboard") }
  }

  func close() {
    guard panel.isVisible else { return }
    panel.orderOut(nil)   // first: giving up the key window comes back here
    search.close()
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

final class FontBar: NSObject {
  let panel = BarPanel(contentRect: NSRect(x: 0, y: 0, width: barWidth(search: searchWidth), height: barHeight),
                       styleMask: [.nonactivatingPanel, .borderless], backing: .buffered, defer: false)
  let name = Picker(items: NSFontManager.shared.availableFontFamilies
                      .filter { !$0.hasPrefix(".") }
                      .sorted { $0.localizedCaseInsensitiveCompare($1) == .orderedAscending },
                    preview: true, listWidth: 280)
  let size = Picker(items: sizes.map(formatSize), preview: false, listWidth: 100) { text in
    // A typed number goes as typed, in or out of the list.
    Double(text.trimmingCharacters(in: .whitespaces).replacingOccurrences(of: ",", with: ".")).map(formatSize)
  }
  let search = SlideSearch()
  lazy var spotlight = SlideSpotlight(script: powerPointScript)
  lazy var searchWidthConstraint = search.box.widthAnchor.constraint(equalToConstant: searchWidth)
  let powerPointScript = PowerPointScript()
  var shown: Selection?
  var timer: Timer?
  var reading = false
  var lastRead = Date.distantPast
  let paneBox = FieldBox()
  let paneButton = PaneButton()
  var toggling = false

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

    let searchTip = "Find a slide in any deck (Victor Tools). Type a few letters; ↑/↓, Return or click opens the deck at that slide."
    search.field.toolTip = searchTip
    search.icon.toolTip = searchTip
    search.onCancel = { [weak self] in self?.giveBackFocus() }
    search.onPick = { [weak self] hit in
      guard let self else { return }
      self.giveBackFocus()
      self.powerPointScript.goTo(path: hit.path, slide: hit.slide) { ok, message in
        if !ok { log("goto: \(message)") }
      }
    }
    search.onFocus = { [weak self] in
      guard let self else { return }
      self.search.box.editing = true
      self.follow()   // just the icon so far: the box grows
      self.panel.makeKey()
      self.panel.makeFirstResponder(self.search.field)
      self.search.search()
    }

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

    let stack = NSStackView(views: [search.box, paneBox, name.box, size.box])
    stack.spacing = 4
    stack.alignment = .centerY
    stack.frame = panel.contentView!.bounds
    stack.autoresizingMask = [.width, .height]
    NSLayoutConstraint.activate([
      searchWidthConstraint,
      search.box.heightAnchor.constraint(equalToConstant: barHeight),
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
      self.search.close()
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
      spotlight.registerHotKey()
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
    search.close()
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
    let room = frame.maxX - rightInset - (frame.midX + 190)
    if fullScreen || room < fontBoxesWidth {
      hide()
      return
    }
    // The 🔍 box takes what room is left: the whole box, just its icon, or nothing;
    // while typed in, the whole box anyway (over the title, for that moment).
    let searchRoom: CGFloat? = search.isActive || room >= barWidth(search: searchWidth) ? searchWidth
      : room >= barWidth(search: searchIconWidth) ? searchIconWidth : nil
    search.box.isHidden = searchRoom == nil
    search.field.isHidden = searchRoom != searchWidth
    if let searchRoom, searchWidthConstraint.constant != searchRoom { searchWidthConstraint.constant = searchRoom }
    let width = searchRoom.map(barWidth) ?? fontBoxesWidth
    let target = NSRect(x: frame.maxX - rightInset - width, y: frame.maxY - titleRowMiddle - barHeight / 2,
                        width: width, height: barHeight)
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
func preview(_ bar: FontBar, dir: String, typed: String?, query: String?) {
  bar.panel.setFrame(NSRect(x: -3000, y: 200, width: barWidth(search: searchWidth), height: barHeight), display: true)
  // `typed` = "empty": nothing with text selected.
  bar.show(typed == "empty" ? nil : Selection(name: "Calibri", size: 28, sample: "Token ROI"))
  bar.panel.orderFrontRegardless()
  // `typed` = "size" opens the size list instead; "search [query]" the slide
  // search with what the server answers to the query ("uber" if none).
  let picker = typed == "size" ? bar.size : bar.name
  var list: NSWindow = picker.list
  var top: NSWindow = bar.panel
  var search: SlideSearch?
  if typed == "search" || typed == "spotlight" {
    // "spotlight [query]": the same search as the floating ⌘⌃3 panel.
    if typed == "spotlight" {
      top = bar.spotlight.panel
      top.setFrame(NSRect(origin: NSPoint(x: -3000, y: 600), size: SlideSpotlight.size), display: true)
      top.orderFrontRegardless()
    }
    let s = typed == "spotlight" ? bar.spotlight.search : bar.search
    search = s
    list = s.list
    s.box.editing = true
    s.field.stringValue = query ?? "uber"
    s.search()
  } else {
    picker.open()
    if let typed, typed != "size", typed != "empty" {
      picker.field.stringValue = typed
      picker.controlTextDidChange(Notification(name: NSControl.textDidChangeNotification))
    }
  }
  let started = Date()
  func snap() {
    // The slides and their pictures come in when they come: wait for them, 30 s at most.
    if let search, !search.settled, Date().timeIntervalSince(started) < 30 {
      return DispatchQueue.main.asyncAfter(deadline: .now() + 0.1, execute: snap)
    }
    for (window, file) in [(top, "bar.png"), (list, "list.png")] {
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
  DispatchQueue.main.asyncAfter(deadline: .now() + 0.6, execute: snap)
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
let bar = FontBar()
if let i = args.firstIndex(of: "--preview") {
  DispatchQueue.main.async {
    preview(bar, dir: args[i + 1], typed: args.count > i + 3 ? args[i + 3] : nil, query: args.count > i + 4 ? args[i + 4] : nil)
  }
}
app.run()
