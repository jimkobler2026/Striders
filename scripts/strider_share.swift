import AppKit
import AVFoundation
import Darwin
import Foundation
import ImageIO
import SwiftUI
import UniformTypeIdentifiers

// Finder-like lists for a Dropbox handoff.
// Each named shortcut folder has its own list. The lists are saved.
// "Make Dropbox folder" writes a disposable tree of directories and absolute
// symlinks for the list you are editing. Deleting that tree never deletes originals.

let sharePathsTypeIdentifier = "com.striders.sharepaths"
let shareMarkerName = ".striders-share.json"

enum SharePlaces {
    static let home = FileManager.default.homeDirectoryForCurrentUser.standardizedFileURL.path
    static let pictures = (home as NSString).appendingPathComponent("Pictures")
    static let caustics = (pictures as NSString).appendingPathComponent("environmental caustics")
    static let animations = "/Users/jim/Development/projects/Striders/animations"
    static let defaultDropbox = (home as NSString).appendingPathComponent("Symfolio")
    static let sharesRoot = (home as NSString).appendingPathComponent("Symfolio shares")

    static let mediaExtensions: Set<String> = [
        "jpg", "jpeg", "png", "gif", "webp", "tif", "tiff", "heic",
        "arw", "cr2", "cr3", "nef", "dng",
        "mov", "mp4", "m4v", "avi",
    ]
    static let videoExtensions: Set<String> = ["mov", "mp4", "m4v", "avi"]
    static let shrinkableExtensions: Set<String> = ["jpg", "jpeg", "png", "tif", "tiff", "heic", "gif", "webp"]
    static let rawExtensions: Set<String> = ["arw", "cr2", "cr3", "nef", "dng"]
}

struct ShareItem: Codable, Equatable, Identifiable, Sendable {
    var id: String
    var sourcePath: String
    var folder: String
    var linkName: String
}

struct SharePlan: Codable, Equatable, Sendable {
    var version: Int = 1
    var id: String
    var dropboxFolder: String
    var rcloneRemote: String
    var browsePath: String
    var sortNewest: Bool
    var folders: [String]
    var items: [ShareItem]

    static func makeDefault() -> SharePlan {
        SharePlan(
            version: 1,
            id: UUID().uuidString,
            dropboxFolder: SharePlaces.defaultDropbox,
            rcloneRemote: "dropbox:Symfolio",
            browsePath: SharePlaces.caustics,
            sortNewest: true,
            folders: [],
            items: []
        )
    }
}

struct NamedShare: Codable, Equatable, Identifiable, Sendable {
    var name: String
    var plan: SharePlan
    var id: String { plan.id }
}

struct ShareLibrary: Codable, Equatable, Sendable {
    var version: Int = 1
    var activeID: String
    var shares: [NamedShare]
}

struct BrowseEntry: Identifiable, Equatable, Sendable {
    var id: String { path }
    var path: String
    var name: String
    var isDirectory: Bool
    var size: Int64
    var modified: Date
}

struct DirectoryPrompt: Equatable, Identifiable {
    var id: String { directoryPath + "->" + shareFolder }
    var shareFolder: String
    var directoryPath: String
    var directoryName: String
    var filePaths: [String]
    var photoCount: Int
    var videoCount: Int
    var otherCount: Int
}

enum ShareError: LocalizedError {
    case protected(String)
    case foreign(String)
    case blocked(String)
    case missingFolder
    case copyRefused(String)

    var errorDescription: String? {
        switch self {
        case .protected(let path):
            return "\(path) is one of your own picture folders. Pick a new empty folder for the Dropbox shortcuts."
        case .foreign(let path):
            return "\(path) already holds real files. Pick an empty folder so those files are not mixed in with shortcuts."
        case .blocked(let path):
            return "A real file is already at \(path). Nothing else was changed. Move that file aside, or delete the Dropbox folder if it is one this app made."
        case .missingFolder:
            return "There is no Dropbox folder to delete."
        case .copyRefused(let message):
            return message
        }
    }
}

struct CopyOptions: Equatable, Sendable {
    var shrinkLarge = true
    var convertRaw = false
    var shrinkThreshold: Int64 = 5_000_000
    var maxEdge = 2040
}

struct CopyReport: Equatable, Sendable {
    var copied: Int
    var alreadyCurrent: Int
    var skippedMissing: Int
    var reduced: Int = 0
    var rawConverted: Int = 0
    var rawUnchanged: Int = 0
    var root: String

    var summary: String {
        var parts = ["Copied \(copied) full file\(copied == 1 ? "" : "s") to \(root)."]
        if reduced > 0 { parts.append("\(reduced) photo\(reduced == 1 ? " was" : "s were") reduced so the longer side is at most 2040 px.") }
        if rawConverted > 0 { parts.append("\(rawConverted) RAW file\(rawConverted == 1 ? " was" : "s were") saved as JPEG.") }
        if rawUnchanged > 0 { parts.append("\(rawUnchanged) RAW file\(rawUnchanged == 1 ? " was" : "s were") copied unchanged.") }
        if alreadyCurrent > 0 { parts.append("\(alreadyCurrent) already matched and were left as they are.") }
        if skippedMissing > 0 { parts.append("\(skippedMissing) missing original\(skippedMissing == 1 ? " was" : "s were") left out.") }
        parts.append("Originals were not moved.")
        return parts.joined(separator: " ")
    }
}

struct GenerateReport: Equatable, Sendable {
    var createdLinks: Int
    var updatedLinks: Int
    var removedLinks: Int
    var skippedMissing: Int
    var root: String

    var summary: String {
        var parts: [String] = []
        parts.append("Dropbox folder ready at \(root).")
        parts.append("\(createdLinks) shortcut\(createdLinks == 1 ? "" : "s") added")
        if updatedLinks > 0 { parts.append("\(updatedLinks) updated") }
        if removedLinks > 0 { parts.append("\(removedLinks) removed") }
        if skippedMissing > 0 {
            parts.append("\(skippedMissing) missing original\(skippedMissing == 1 ? "" : "s") left out")
        }
        return parts.joined(separator: ", ").replacingOccurrences(of: ".,", with: ".")
    }
}

enum ShareFolderState: Equatable, Sendable {
    case absent
    case current
    case stale
    case foreign(String)
}

enum SharePaths {
    static func normalize(_ path: String) -> String {
        (path as NSString).standardizingPath
    }

    static func isInside(_ path: String, root: String) -> Bool {
        let path = normalize(path)
        let root = normalize(root)
        if path == root { return true }
        let prefix = root.hasSuffix("/") ? root : root + "/"
        return path.hasPrefix(prefix)
    }

    static func join(_ folder: String, _ name: String) -> String {
        folder.isEmpty ? name : folder + "/" + name
    }

    static func child(_ root: String, _ relative: String) -> String {
        if relative.isEmpty { return normalize(root) }
        return normalize(root) + "/" + relative
    }

    static func canonicalFile(_ path: String) -> String? {
        let url = URL(fileURLWithPath: normalize(path))
        var isDir: ObjCBool = false
        let exists = FileManager.default.fileExists(atPath: url.path, isDirectory: &isDir)
        if !exists || isDir.boolValue { return nil }
        return url.resolvingSymlinksInPath().path
    }

    static func extensionOf(_ path: String) -> String {
        (path as NSString).pathExtension.lowercased()
    }

    static func isMedia(_ path: String) -> Bool {
        SharePlaces.mediaExtensions.contains(extensionOf(path))
    }

    static func isVideo(_ path: String) -> Bool {
        SharePlaces.videoExtensions.contains(extensionOf(path))
    }

    static func symbolName(_ path: String) -> String {
        if isVideo(path) { return "film" }
        if isMedia(path) { return "photo" }
        return "doc"
    }

    static func displayName(_ path: String) -> String {
        (path as NSString).lastPathComponent
    }

    static func placeName(_ path: String) -> String {
        switch normalize(path) {
        case normalize(SharePlaces.home):
            return "Home"
        case normalize(SharePlaces.pictures):
            return "Pictures"
        case normalize(SharePlaces.caustics):
            return "Caustics"
        case normalize(SharePlaces.animations):
            return "Animations"
        default:
            return displayName(path)
        }
    }

    static func uniqueLinkName(desired: String, taken: [String]) -> String {
        let ns = desired as NSString
        let ext = ns.pathExtension
        let stem = ext.isEmpty ? desired : ns.deletingPathExtension
        func conflicts(_ name: String) -> Bool {
            taken.contains { $0.compare(name, options: [.caseInsensitive, .diacriticInsensitive]) == .orderedSame }
        }
        if !conflicts(desired) { return desired }
        var n = 2
        while true {
            let candidate = ext.isEmpty ? "\(stem) \(n)" : "\(stem) \(n).\(ext)"
            if !conflicts(candidate) { return candidate }
            n += 1
        }
    }

    static func ancestors(of folder: String) -> [String] {
        let parts = folder.split(separator: "/").map(String.init)
        var built: [String] = []
        var current = ""
        for part in parts where !part.isEmpty && part != "." && part != ".." {
            current = current.isEmpty ? part : current + "/" + part
            built.append(current)
        }
        return built
    }
}

enum Browse {
    static func list(_ path: String) -> [BrowseEntry] {
        let url = URL(fileURLWithPath: SharePaths.normalize(path))
        let keys: [URLResourceKey] = [.isDirectoryKey, .isSymbolicLinkKey, .fileSizeKey, .contentModificationDateKey, .nameKey]
        guard let urls = try? FileManager.default.contentsOfDirectory(
            at: url,
            includingPropertiesForKeys: keys,
            options: [.skipsHiddenFiles]
        ) else {
            return []
        }
        var entries: [BrowseEntry] = []
        for fileURL in urls {
            guard let values = try? fileURL.resourceValues(forKeys: Set(keys)) else { continue }
            if values.isSymbolicLink == true { continue }
            let isDir = values.isDirectory == true
            let name = values.name ?? fileURL.lastPathComponent
            entries.append(
                BrowseEntry(
                    path: fileURL.path,
                    name: name,
                    isDirectory: isDir,
                    size: Int64(values.fileSize ?? 0),
                    modified: values.contentModificationDate ?? .distantPast
                )
            )
        }
        return entries
    }

    static func filesDirectlyInside(_ path: String) -> [String] {
        list(path).filter { !$0.isDirectory }.map(\.path).sorted()
    }
}

enum ShareDisk {
    static func planURL() -> URL {
        let base = FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent("Library/Application Support/Striders", isDirectory: true)
        try? FileManager.default.createDirectory(at: base, withIntermediateDirectories: true)
        return base.appendingPathComponent("share-plan.json")
    }

    static func loadPlan() -> SharePlan {
        let url = planURL()
        guard let data = try? Data(contentsOf: url) else { return SharePlan.makeDefault() }
        do {
            return try JSONDecoder().decode(SharePlan.self, from: data)
        } catch {
            let bad = url.deletingLastPathComponent().appendingPathComponent("share-plan.unreadable.json")
            try? FileManager.default.copyItem(at: url, to: bad)
            return SharePlan.makeDefault()
        }
    }

    static func savePlan(_ plan: SharePlan) {
        let encoder = JSONEncoder()
        encoder.outputFormatting = [.prettyPrinted, .sortedKeys]
        guard let data = try? encoder.encode(plan) else { return }
        try? data.write(to: planURL(), options: .atomic)
    }

    static func libraryURL() -> URL {
        planURL().deletingLastPathComponent().appendingPathComponent("share-library.json")
    }

    /// Loads every shortcut folder. The first launch imports the single list
    /// from share-plan.json and leaves that file in place.
    static func loadLibrary() -> ShareLibrary {
        let url = libraryURL()
        if FileManager.default.fileExists(atPath: url.path) {
            if let data = try? Data(contentsOf: url),
               let decoded = try? JSONDecoder().decode(ShareLibrary.self, from: data),
               !decoded.shares.isEmpty {
                var library = decoded
                if !library.shares.contains(where: { $0.plan.id == library.activeID }) {
                    library.activeID = library.shares[0].plan.id
                    saveLibrary(library)
                }
                return library
            }
            let bad = url.deletingLastPathComponent().appendingPathComponent("share-library.unreadable.json")
            try? FileManager.default.removeItem(at: bad)
            try? FileManager.default.copyItem(at: url, to: bad)
        }
        let plan = loadPlan()
        let leaf = SharePaths.displayName(plan.dropboxFolder)
        let name = leaf.isEmpty ? "Symfolio" : leaf
        let library = ShareLibrary(version: 1, activeID: plan.id, shares: [NamedShare(name: name, plan: plan)])
        saveLibrary(library)
        return library
    }

    static func saveLibrary(_ library: ShareLibrary) {
        let encoder = JSONEncoder()
        encoder.outputFormatting = [.prettyPrinted, .sortedKeys]
        guard let data = try? encoder.encode(library) else { return }
        try? data.write(to: libraryURL(), options: .atomic)
    }

    /// A new shortcut folder lives under ~/Symfolio shares, outside any folder
    /// this app has already filled with shortcuts.
    static func shortcutFolder(named name: String, taken: [String]) -> String? {
        let parent = SharePaths.normalize(SharePlaces.sharesRoot)
        var leaf = name
        var suffix = 2
        while suffix < 100 {
            let candidate = SharePaths.normalize((parent as NSString).appendingPathComponent(leaf))
            if !SharePaths.isInside(candidate, root: parent) || candidate == parent { return nil }
            let used = taken.contains {
                SharePaths.normalize($0).compare(candidate, options: [.caseInsensitive]) == .orderedSame
            }
            if !used { return candidate }
            leaf = "\(name) \(suffix)"
            suffix += 1
        }
        return nil
    }

    /// Same as shortcutFolder, skipping a path that already holds something else.
    static func availableShortcutFolder(named name: String, taken: [String]) -> String? {
        var taken = taken
        var tries = 0
        while tries < 100 {
            guard let candidate = shortcutFolder(named: name, taken: taken) else { return nil }
            if shortcutDestinationIsFree(candidate) { return candidate }
            taken.append(candidate)
            tries += 1
        }
        return nil
    }

    private static func shortcutDestinationIsFree(_ path: String) -> Bool {
        var isDir: ObjCBool = false
        if !FileManager.default.fileExists(atPath: path, isDirectory: &isDir) { return true }
        if !isDir.boolValue { return false }
        return isEmptyEnough(path)
    }

    static func protected(_ root: String) -> Bool {
        let root = SharePaths.normalize(root)
        if root == "/" || root == "/Users" || root == SharePlaces.home { return true }
        let inner = protectedPlaces()
        for place in inner {
            if root == place { return true }
            if SharePaths.isInside(root, root: place) { return true }
            if SharePaths.isInside(place, root: root) { return true }
        }
        if !SharePaths.isInside(root, root: SharePlaces.home) { return true }
        return false
    }

    static func identity(_ path: String) -> String? {
        guard let kind = try? nodeKind(path) else { return nil }
        return "\(kind.device):\(kind.inode)"
    }

    private struct NodeKind {
        enum Kind { case symlink, directory, file }
        var kind: Kind
        var inode: UInt64
        var device: Int32
    }

    /// lstat, so a shortcut is reported as a shortcut and is never followed.
    private static func nodeKind(_ path: String) throws -> NodeKind? {
        var info = stat()
        let rc = path.withCString { lstat($0, &info) }
        if rc != 0 {
            if errno == ENOENT { return nil }
            throw ShareError.blocked(path)
        }
        let kind: NodeKind.Kind
        switch info.st_mode & S_IFMT {
        case S_IFLNK: kind = .symlink
        case S_IFDIR: kind = .directory
        default: kind = .file
        }
        return NodeKind(kind: kind, inode: UInt64(info.st_ino), device: Int32(info.st_dev))
    }

    private static func protectedPlaces() -> [String] {
        [
            SharePlaces.pictures,
            SharePlaces.caustics,
            SharePlaces.animations,
            "/Users/jim/Development/projects/Striders",
        ].map(SharePaths.normalize)
    }

    private static func sameInodeAsProtected(_ node: NodeKind) -> Bool {
        for place in protectedPlaces() {
            guard let other = try? nodeKind(place) else { continue }
            if other.device == node.device && other.inode == node.inode { return true }
        }
        return false
    }

    static func expected(plan: SharePlan) -> (links: [(relative: String, target: String, folder: String, linkName: String)], missing: Int) {
        var links: [(relative: String, target: String, folder: String, linkName: String)] = []
        var missing = 0
        for item in plan.items {
            guard let target = SharePaths.canonicalFile(item.sourcePath) else {
                missing += 1
                continue
            }
            links.append((SharePaths.join(item.folder, item.linkName), target, item.folder, item.linkName))
        }
        return (links, missing)
    }

    static func inspect(plan: SharePlan) -> ShareFolderState {
        let root = SharePaths.normalize(plan.dropboxFolder)
        var isDir: ObjCBool = false
        if !FileManager.default.fileExists(atPath: root, isDirectory: &isDir) || !isDir.boolValue {
            return .absent
        }
        if protected(root) { return .foreign(root) }
        guard markerID(root) == plan.id else {
            return .foreign(root)
        }
        let want = expected(plan: plan)
        let wantMap = Dictionary(want.links.map { ($0.relative, $0.target) }, uniquingKeysWith: { a, _ in a })
        guard let found = try? symlinkMap(root: root) else { return .foreign(root) }
        if found == wantMap, foldersExist(plan, root: root) {
            return .current
        }
        return .stale
    }

    static func generate(plan: SharePlan) throws -> GenerateReport {
        let root = SharePaths.normalize(plan.dropboxFolder)
        if protected(root) { throw ShareError.protected(root) }
        if try nodeKind(root) != nil {
            try requireRealShareDirectory(root)
            if markerID(root) != plan.id && !isEmptyEnough(root) {
                throw ShareError.foreign(root)
            }
            try preflight(plan: plan, root: root)
        }
        try ensureRealDirectory(root)
        try writeMarker(plan, root: root)
        for folder in plan.folders {
            try ensureRealDirectory(SharePaths.child(root, folder))
        }
        let fm = FileManager.default
        let want = expected(plan: plan)
        var created = 0
        var updated = 0
        for link in want.links {
            let dest = SharePaths.child(root, link.relative)
            if !SharePaths.isInside(dest, root: root) || dest == root { throw ShareError.blocked(dest) }
            try ensureRealDirectory((dest as NSString).deletingLastPathComponent)
            if let kind = try nodeKind(dest) {
                if kind.kind != .symlink { throw ShareError.blocked(dest) }
                let current = try fm.destinationOfSymbolicLink(atPath: dest)
                if SharePaths.normalize(current) == link.target || SharePaths.canonicalFile(current) == link.target {
                    continue
                }
                try unlinkShortcut(dest, root: root)
                try fm.createSymbolicLink(atPath: dest, withDestinationPath: link.target)
                updated += 1
            } else {
                try fm.createSymbolicLink(atPath: dest, withDestinationPath: link.target)
                created += 1
            }
        }
        let removed = try prune(plan: plan, root: root, keep: Set(want.links.map(\.relative)))
        return GenerateReport(
            createdLinks: created,
            updatedLinks: updated,
            removedLinks: removed,
            skippedMissing: want.missing,
            root: root
        )
    }

    static func copyFullFiles(plan: SharePlan, root rawRoot: String, options: CopyOptions = CopyOptions()) throws -> CopyReport {
        let root = SharePaths.normalize(rawRoot)
        let shortcuts = SharePaths.normalize(plan.dropboxFolder)
        if protected(root) { throw ShareError.protected(root) }
        if root == shortcuts || SharePaths.isInside(root, root: shortcuts) {
            throw ShareError.copyRefused("\(root) is the shortcut folder. Choose a different folder for the full copies.")
        }
        if try nodeKind(root) != nil {
            try requireRealShareDirectory(root)
        }
        try ensureRealDirectory(root)
        for folder in plan.folders {
            try ensureRealDirectory(SharePaths.child(root, folder))
        }
        let want = expected(plan: plan)
        var copied = 0
        var alreadyCurrent = 0
        var reduced = 0
        var rawConverted = 0
        var rawUnchanged = 0
        var usedNames: [String: [String]] = [:]
        for link in want.links {
            if SharePaths.isInside(link.target, root: root) {
                throw ShareError.copyRefused("The copy folder is inside the original pictures. Choose a folder outside Pictures.")
            }
            let treatment = preparedCopy(source: link.target, options: options)
            let desired = treatment == .shrinkJPEG || treatment == .rawJPEG
                ? jpegFileName(link.linkName)
                : link.linkName
            let taken = usedNames[link.folder] ?? []
            let finalName = SharePaths.uniqueLinkName(desired: desired, taken: taken)
            usedNames[link.folder, default: []].append(finalName)
            let dest = SharePaths.child(root, SharePaths.join(link.folder, finalName))
            if !SharePaths.isInside(dest, root: root) || dest == root || SharePaths.isInside(dest, root: shortcuts) {
                throw ShareError.copyRefused("The copy would be written into the shortcut folder or the originals. Nothing was changed.")
            }
            try ensureRealDirectory((dest as NSString).deletingLastPathComponent)
            switch try writePrepared(from: link.target, to: dest, root: root, treatment: treatment, options: options) {
            case .copied:
                copied += 1
            case .already:
                alreadyCurrent += 1
            case .reduced:
                copied += 1
                reduced += 1
            case .rawConverted:
                copied += 1
                rawConverted += 1
            case .rawUnchanged:
                copied += 1
                rawUnchanged += 1
            }
            let stale = SharePaths.child(root, SharePaths.join(link.folder, link.linkName))
            if stale != dest, (try? nodeKind(stale))?.kind == .file {
                try unlinkRegularCopy(stale, root: root, sourceID: identity(link.target))
            }
        }
        return CopyReport(
            copied: copied,
            alreadyCurrent: alreadyCurrent,
            skippedMissing: want.missing,
            reduced: reduced,
            rawConverted: rawConverted,
            rawUnchanged: rawUnchanged,
            root: root
        )
    }

    private enum PreparedCopy {
        case passthrough
        case shrinkJPEG
        case rawJPEG
        case rawPassthrough
    }

    private enum WriteResult {
        case copied
        case already
        case reduced
        case rawConverted
        case rawUnchanged
    }

    private static func preparedCopy(source: String, options: CopyOptions) -> PreparedCopy {
        let ext = SharePaths.extensionOf(source)
        if SharePlaces.rawExtensions.contains(ext) {
            return options.convertRaw ? .rawJPEG : .rawPassthrough
        }
        guard options.shrinkLarge, SharePlaces.shrinkableExtensions.contains(ext) else { return .passthrough }
        guard byteCount(source) > options.shrinkThreshold else { return .passthrough }
        guard let size = pixelSize(source), max(size.0, size.1) > options.maxEdge else { return .passthrough }
        return .shrinkJPEG
    }

    private static func jpegFileName(_ name: String) -> String {
        let ns = name as NSString
        let ext = ns.pathExtension.lowercased()
        if ext == "jpg" || ext == "jpeg" { return name }
        let stem = ns.deletingPathExtension
        return stem.isEmpty ? name + ".jpg" : "\(stem).jpg"
    }

    private static func writePrepared(from source: String, to dest: String, root: String, treatment: PreparedCopy, options: CopyOptions) throws -> WriteResult {
        switch treatment {
        case .passthrough:
            return try writeFullCopy(from: source, to: dest, root: root) ? .copied : .already
        case .rawPassthrough:
            return try writeFullCopy(from: source, to: dest, root: root) ? .rawUnchanged : .already
        case .shrinkJPEG, .rawJPEG:
            if fittedCopyIsCurrent(source: source, dest: dest, maxEdge: options.maxEdge) {
                return .already
            }
            do {
                try replaceWithJPEG(from: source, to: dest, root: root, maxEdge: options.maxEdge)
                return treatment == .rawJPEG ? .rawConverted : .reduced
            } catch {
                let wrote = try writeFullCopy(from: source, to: dest, root: root)
                if treatment == .rawJPEG { return wrote ? .rawUnchanged : .already }
                return wrote ? .copied : .already
            }
        }
    }

    /// Copies bytes into a new file inside the copy folder. Returns false when that copy already matches.
    private static func writeFullCopy(from source: String, to dest: String, root: String) throws -> Bool {
        guard let sourceKind = try nodeKind(source), sourceKind.kind == .file else {
            throw ShareError.copyRefused("\(source) is not a regular file, so it was not copied.")
        }
        let sourceID = identity(source)
        if let existing = try nodeKind(dest) {
            if identity(dest) == sourceID || sameInodeAsProtected(existing) {
                throw ShareError.copyRefused("The copy would replace the original file. Nothing was changed.")
            }
            if existing.kind == .symlink {
                try unlinkShortcut(dest, root: root)
            } else if existing.kind == .file, copyMatches(source: source, dest: dest) {
                return false
            } else if existing.kind == .file {
                try unlinkRegularCopy(dest, root: root, sourceID: sourceID)
            } else {
                throw ShareError.blocked(dest)
            }
        }
        try FileManager.default.copyItem(atPath: source, toPath: dest)
        guard let copied = try nodeKind(dest), copied.kind == .file, identity(dest) != sourceID else {
            throw ShareError.copyRefused("The file at \(dest) did not stay a separate copy. Nothing else was changed.")
        }
        return true
    }

    private static func byteCount(_ path: String) -> Int64 {
        let attrs = try? FileManager.default.attributesOfItem(atPath: path)
        return (attrs?[.size] as? NSNumber)?.int64Value ?? 0
    }

    private static func modified(_ path: String) -> Date? {
        let attrs = try? FileManager.default.attributesOfItem(atPath: path)
        return attrs?[.modificationDate] as? Date
    }

    static func pixelSize(_ path: String) -> (Int, Int)? {
        let url = URL(fileURLWithPath: path) as CFURL
        guard let source = CGImageSourceCreateWithURL(url, nil),
              let props = CGImageSourceCopyPropertiesAtIndex(source, 0, nil) as? [CFString: Any]
        else { return nil }
        func integer(_ key: CFString) -> Int? {
            if let value = props[key] as? Int { return value }
            if let value = props[key] as? NSNumber { return value.intValue }
            return nil
        }
        guard var width = integer(kCGImagePropertyPixelWidth),
              var height = integer(kCGImagePropertyPixelHeight),
              width > 0, height > 0
        else { return nil }
        if let orientation = integer(kCGImagePropertyOrientation), (5...8).contains(orientation) {
            swap(&width, &height)
        }
        return (width, height)
    }

    private static func fittedCopyIsCurrent(source: String, dest: String, maxEdge: Int) -> Bool {
        guard (try? nodeKind(dest))?.kind == .file, identity(dest) != identity(source) else { return false }
        guard let sourceDate = modified(source), let destDate = modified(dest), destDate >= sourceDate else { return false }
        guard let size = pixelSize(dest) else { return false }
        return max(size.0, size.1) <= maxEdge
    }

    private static func replaceWithJPEG(from source: String, to dest: String, root: String, maxEdge: Int) throws {
        let sourceID = identity(source)
        let temp = dest + ".writing"
        guard SharePaths.isInside(temp, root: root), temp != root else {
            throw ShareError.copyRefused("Could not reduce \(SharePaths.displayName(source)).")
        }
        if (try? nodeKind(temp)) != nil {
            try unlinkRegularCopy(temp, root: root, sourceID: sourceID)
        }
        do {
            try encodeJPEG(from: source, to: temp, maxEdge: maxEdge)
        } catch {
            if (try? nodeKind(temp)) != nil {
                try? unlinkRegularCopy(temp, root: root, sourceID: sourceID)
            }
            throw error
        }
        guard (try? nodeKind(temp))?.kind == .file, identity(temp) != sourceID else {
            try? unlinkRegularCopy(temp, root: root, sourceID: sourceID)
            throw ShareError.copyRefused("Could not reduce \(SharePaths.displayName(source)).")
        }
        if let existing = try nodeKind(dest) {
            if identity(dest) == sourceID || sameInodeAsProtected(existing) {
                try? unlinkRegularCopy(temp, root: root, sourceID: sourceID)
                throw ShareError.copyRefused("The copy would replace the original file. Nothing was changed.")
            }
            if existing.kind == .symlink {
                try unlinkShortcut(dest, root: root)
            } else if existing.kind == .file {
                try unlinkRegularCopy(dest, root: root, sourceID: sourceID)
            } else {
                throw ShareError.blocked(dest)
            }
        }
        let renamed = temp.withCString { tempPointer in
            dest.withCString { destPointer in
                rename(tempPointer, destPointer)
            }
        }
        if renamed != 0 {
            try? unlinkRegularCopy(temp, root: root, sourceID: sourceID)
            throw ShareError.copyRefused("Could not reduce \(SharePaths.displayName(source)).")
        }
    }

    private static func encodeJPEG(from source: String, to dest: String, maxEdge: Int) throws {
        let sourceURL = URL(fileURLWithPath: source) as CFURL
        guard let imageSource = CGImageSourceCreateWithURL(sourceURL, nil) else {
            throw ShareError.copyRefused("Could not read \(SharePaths.displayName(source)).")
        }
        let options: [CFString: Any] = [
            kCGImageSourceCreateThumbnailFromImageAlways: true,
            kCGImageSourceCreateThumbnailWithTransform: true,
            kCGImageSourceThumbnailMaxPixelSize: maxEdge,
        ]
        guard let image = CGImageSourceCreateThumbnailAtIndex(imageSource, 0, options as CFDictionary) else {
            throw ShareError.copyRefused("Could not reduce \(SharePaths.displayName(source)).")
        }
        guard max(image.width, image.height) <= maxEdge else {
            throw ShareError.copyRefused("Could not reduce \(SharePaths.displayName(source)).")
        }
        let destURL = URL(fileURLWithPath: dest) as CFURL
        guard let destination = CGImageDestinationCreateWithURL(destURL, UTType.jpeg.identifier as CFString, 1, nil) else {
            throw ShareError.copyRefused("Could not reduce \(SharePaths.displayName(source)).")
        }
        let properties = [kCGImageDestinationLossyCompressionQuality: 0.85] as CFDictionary
        CGImageDestinationAddImage(destination, image, properties)
        guard CGImageDestinationFinalize(destination) else {
            throw ShareError.copyRefused("Could not reduce \(SharePaths.displayName(source)).")
        }
    }

    private static func copyMatches(source: String, dest: String) -> Bool {
        guard (try? nodeKind(source))?.kind == .file, (try? nodeKind(dest))?.kind == .file else { return false }
        let sourceAttrs = try? FileManager.default.attributesOfItem(atPath: source)
        let destAttrs = try? FileManager.default.attributesOfItem(atPath: dest)
        let sourceSize = (sourceAttrs?[.size] as? NSNumber)?.int64Value
        let destSize = (destAttrs?[.size] as? NSNumber)?.int64Value
        let sourceDate = sourceAttrs?[.modificationDate] as? Date
        let destDate = destAttrs?[.modificationDate] as? Date
        return sourceSize != nil && sourceSize == destSize && sourceDate != nil && sourceDate == destDate
    }

    private static func unlinkRegularCopy(_ path: String, root: String, sourceID: String?) throws {
        let path = SharePaths.normalize(path)
        let root = SharePaths.normalize(root)
        guard SharePaths.isInside(path, root: root), path != root else { throw ShareError.blocked(path) }
        guard let kind = try nodeKind(path), kind.kind == .file else { throw ShareError.blocked(path) }
        if sameInodeAsProtected(kind) || identity(path) == sourceID {
            throw ShareError.copyRefused("The copy would replace the original file. Nothing was changed.")
        }
        if unlink(path) != 0 { throw ShareError.blocked(path) }
    }

    static func deleteShareFolder(plan: SharePlan) throws {
        let root = SharePaths.normalize(plan.dropboxFolder)
        if try nodeKind(root) == nil { throw ShareError.missingFolder }
        try requireRealShareDirectory(root)
        if markerID(root) != plan.id { throw ShareError.foreign(root) }
        let entries = try collect(root)
        var shortcuts: [String] = []
        var junk: [String] = []
        var directories: [String] = []
        for (path, kind) in entries where path != root {
            switch kind.kind {
            case .symlink:
                shortcuts.append(path)
            case .directory:
                directories.append(path)
            case .file:
                let name = (path as NSString).lastPathComponent
                if name == shareMarkerName || name == ".DS_Store" {
                    junk.append(path)
                } else {
                    throw ShareError.blocked(path)
                }
            }
        }
        // Nothing is removed until every entry has been classified. Originals are
        // not in this list: shortcuts are unlinked, and directories are removed
        // with rmdir, which fails unless they are already empty.
        for path in shortcuts + junk {
            try unlinkShortcut(path, root: root)
        }
        for path in directories.sorted(by: { $0.count > $1.count }) {
            try rmdirEmpty(path, root: root)
        }
        try rmdirEmpty(root, root: (root as NSString).deletingLastPathComponent)
    }

    private static func preflight(plan: SharePlan, root: String) throws {
        for link in expected(plan: plan).links {
            let dest = SharePaths.child(root, link.relative)
            guard let kind = try nodeKind(dest) else { continue }
            if kind.kind != .symlink { throw ShareError.blocked(dest) }
        }
    }

    private static func prune(plan: SharePlan, root: String, keep: Set<String>) throws -> Int {
        var stale: [String] = []
        for (path, kind) in try collect(root) where kind.kind == .symlink {
            let rel = String(path.dropFirst(SharePaths.normalize(root).count + 1))
            if !keep.contains(rel) { stale.append(path) }
        }
        for path in stale {
            try unlinkShortcut(path, root: root)
        }
        try removeEmptyDirectories(plan: plan, root: root)
        return stale.count
    }

    private static func removeEmptyDirectories(plan: SharePlan, root: String) throws {
        let keep = Set(plan.folders.map { SharePaths.child(root, $0) })
        let directories = try collect(root).compactMap { path, kind -> String? in
            guard kind.kind == .directory, path != root, !keep.contains(path) else { return nil }
            return path
        }
        for dir in directories.sorted(by: { $0.count > $1.count }) {
            let names = (try? FileManager.default.contentsOfDirectory(atPath: dir)) ?? ["kept"]
            for name in names where name == ".DS_Store" {
                try unlinkShortcut(dir + "/.DS_Store", root: root)
            }
            let left = (try? FileManager.default.contentsOfDirectory(atPath: dir)) ?? ["kept"]
            if left.isEmpty {
                try rmdirEmpty(dir, root: root)
            }
        }
    }

    private static func foldersExist(_ plan: SharePlan, root: String) -> Bool {
        for folder in plan.folders {
            let path = SharePaths.child(root, folder)
            guard let kind = try? nodeKind(path), kind.kind == .directory else { return false }
        }
        return true
    }

    private static func symlinkMap(root: String) throws -> [String: String] {
        let fm = FileManager.default
        var found: [String: String] = [:]
        for (path, kind) in try collect(root) {
            let name = (path as NSString).lastPathComponent
            if name == shareMarkerName || name == ".DS_Store" { continue }
            switch kind.kind {
            case .symlink:
                let rel = String(path.dropFirst(SharePaths.normalize(root).count + 1))
                let dest = try fm.destinationOfSymbolicLink(atPath: path)
                found[rel] = SharePaths.canonicalFile(dest) ?? SharePaths.normalize(dest)
            case .directory:
                continue
            case .file:
                throw ShareError.foreign(root)
            }
        }
        return found
    }

    private static func collect(_ root: String) throws -> [(String, NodeKind)] {
        try requireRealShareDirectory(root)
        var found: [(String, NodeKind)] = []
        try walk(root) { path, kind in
            found.append((path, kind))
        }
        return found
    }

    /// Walks real directories only. A shortcut is recorded and not followed.
    private static func walk(_ path: String, visit: (String, NodeKind) throws -> Void) throws {
        guard let kind = try nodeKind(path) else { return }
        try visit(path, kind)
        guard kind.kind == .directory else { return }
        let names = try FileManager.default.contentsOfDirectory(atPath: path)
        for name in names where name != "." && name != ".." {
            try walk(path + "/" + name, visit: visit)
        }
    }

    private static func requireRealShareDirectory(_ path: String) throws {
        if protected(path) { throw ShareError.protected(path) }
        guard let kind = try nodeKind(path) else { throw ShareError.missingFolder }
        if kind.kind != .directory || sameInodeAsProtected(kind) {
            throw ShareError.protected(path)
        }
    }

    private static func ensureRealDirectory(_ path: String) throws {
        if let kind = try nodeKind(path) {
            if kind.kind != .directory || sameInodeAsProtected(kind) {
                throw ShareError.blocked(path)
            }
            return
        }
        let parent = (path as NSString).deletingLastPathComponent
        guard let parentKind = try nodeKind(parent), parentKind.kind == .directory, !sameInodeAsProtected(parentKind) else {
            throw ShareError.blocked(parent)
        }
        if mkdir(path, 0o755) != 0 {
            throw ShareError.blocked(path)
        }
        guard let created = try nodeKind(path), created.kind == .directory else {
            throw ShareError.blocked(path)
        }
    }

    private static func isEmptyEnough(_ root: String) -> Bool {
        guard let names = try? FileManager.default.contentsOfDirectory(atPath: root) else { return false }
        return names.allSatisfy { $0 == ".DS_Store" || $0 == shareMarkerName }
    }

    private static func markerID(_ root: String) -> String? {
        let url = URL(fileURLWithPath: root).appendingPathComponent(shareMarkerName)
        guard let data = try? Data(contentsOf: url),
              let json = try? JSONSerialization.jsonObject(with: data) as? [String: Any]
        else { return nil }
        return json["id"] as? String
    }

    private static func writeMarker(_ plan: SharePlan, root: String) throws {
        let body: [String: String] = [
            "id": plan.id,
            "kind": "striders-share-shortcuts",
            "note": "Shortcuts only. Deleting this folder does not delete the original pictures.",
        ]
        let data = try JSONSerialization.data(withJSONObject: body, options: [.prettyPrinted])
        let url = URL(fileURLWithPath: root).appendingPathComponent(shareMarkerName)
        try data.write(to: url, options: .atomic)
    }

    /// Removes a shortcut itself. unlink never follows a shortcut, so the original stays.
    private static func unlinkShortcut(_ path: String, root: String) throws {
        let path = SharePaths.normalize(path)
        let root = SharePaths.normalize(root)
        guard SharePaths.isInside(path, root: root), path != root else { throw ShareError.blocked(path) }
        guard let kind = try nodeKind(path) else { return }
        switch kind.kind {
        case .symlink:
            break
        case .file:
            let name = (path as NSString).lastPathComponent
            guard name == shareMarkerName || name == ".DS_Store" else { throw ShareError.blocked(path) }
        case .directory:
            throw ShareError.blocked(path)
        }
        if unlink(path) != 0 { throw ShareError.blocked(path) }
    }

    /// Removes an empty directory. rmdir does not recurse and does not follow shortcuts.
    private static func rmdirEmpty(_ path: String, root: String) throws {
        let path = SharePaths.normalize(path)
        let root = SharePaths.normalize(root)
        guard SharePaths.isInside(path, root: root) else { throw ShareError.blocked(path) }
        guard let kind = try nodeKind(path), kind.kind == .directory, !sameInodeAsProtected(kind) else {
            throw ShareError.blocked(path)
        }
        if rmdir(path) != 0 { throw ShareError.blocked(path) }
    }
}

enum PlanEditing {
    static func addFolder(_ raw: String, parent: String?, plan: inout SharePlan) -> String? {
        let cleaned = raw.trimmingCharacters(in: .whitespacesAndNewlines)
        if cleaned.isEmpty { return "Type a folder name." }
        if cleaned.contains("/") || cleaned.contains(":") || cleaned.hasPrefix(".") {
            return "Use a plain folder name, without slashes."
        }
        let full = parent.map { SharePaths.join($0, cleaned) } ?? cleaned
        if plan.folders.contains(where: { $0.compare(full, options: [.caseInsensitive]) == .orderedSame }) {
            return "That folder is already in the list."
        }
        for ancestor in SharePaths.ancestors(of: full) where !plan.folders.contains(ancestor) {
            plan.folders.append(ancestor)
        }
        return nil
    }

    static func addFiles(_ paths: [String], to folder: String, plan: inout SharePlan) -> String {
        guard plan.folders.contains(folder) else { return "Choose a share folder first." }
        var added = 0
        var moved = 0
        var already = 0
        var skipped = 0
        for path in paths {
            guard let canonical = SharePaths.canonicalFile(path) else {
                skipped += 1
                continue
            }
            if SharePaths.isInside(canonical, root: plan.dropboxFolder) {
                skipped += 1
                continue
            }
            if let index = plan.items.firstIndex(where: { $0.id == canonical }) {
                if plan.items[index].folder == folder {
                    already += 1
                } else {
                    plan.items[index].folder = folder
                    let taken = plan.items.filter { $0.folder == folder && $0.id != canonical }.map(\.linkName)
                    plan.items[index].linkName = SharePaths.uniqueLinkName(
                        desired: SharePaths.displayName(canonical),
                        taken: taken
                    )
                    moved += 1
                }
                continue
            }
            let taken = plan.items.filter { $0.folder == folder }.map(\.linkName)
            let name = SharePaths.uniqueLinkName(desired: SharePaths.displayName(canonical), taken: taken)
            plan.items.append(ShareItem(id: canonical, sourcePath: canonical, folder: folder, linkName: name))
            added += 1
        }
        var parts: [String] = []
        if added > 0 { parts.append("Added \(added) to \(folder)") }
        if moved > 0 { parts.append("Moved \(moved) to \(folder)") }
        if already > 0 { parts.append("\(already) already in \(folder)") }
        if skipped > 0 { parts.append("\(skipped) skipped") }
        if parts.isEmpty { return "Nothing was added." }
        return parts.joined(separator: ". ") + "."
    }

    static func deleteFolder(_ folder: String, plan: inout SharePlan) {
        plan.folders.removeAll { $0 == folder || $0.hasPrefix(folder + "/") }
        plan.items.removeAll { $0.folder == folder || $0.folder.hasPrefix(folder + "/") }
    }
}

enum ShareSelfTest {
    static func run() -> Int32 {
        let fm = FileManager.default
        let root = fm.temporaryDirectory.appendingPathComponent("strider-share-test-\(UUID().uuidString)", isDirectory: true)
        defer { try? fm.removeItem(at: root) }
        let originals = root.appendingPathComponent("originals", isDirectory: true)
        let nested = originals.appendingPathComponent("nested", isDirectory: true)
        do {
            try fm.createDirectory(at: nested, withIntermediateDirectories: true)
            let photoA = originals.appendingPathComponent("Keeper.jpg")
            let photoB = nested.appendingPathComponent("Second.jpg")
            try Data([0xFF, 0xD8, 0xFF, 0xD9]).write(to: photoA)
            try Data([0xFF, 0xD8, 0xFF, 0xD9]).write(to: photoB)
            var plan = SharePlan.makeDefault()
            if PlanEditing.addFolder("Caustics", parent: nil, plan: &plan) != nil { return fail("folder") }
            if PlanEditing.addFolder("Closeups", parent: "Caustics", plan: &plan) != nil { return fail("subfolder") }
            _ = PlanEditing.addFiles([photoA.path], to: "Caustics", plan: &plan)
            _ = PlanEditing.addFiles([photoB.path], to: "Caustics/Closeups", plan: &plan)
            _ = PlanEditing.addFiles([photoA.path], to: "Caustics", plan: &plan)
            if plan.items.count != 2 { return fail("count \(plan.items.count)") }
            if ShareDisk.protected(SharePlaces.caustics) == false { return fail("protect pictures") }
            if ShareDisk.protected(SharePlaces.home) == false { return fail("protect home") }
            let code = runDiskChecks(photoA: photoA.path, photoB: photoB.path)
            if code != 0 { return code }
            let separate = runSeparateFolders(photoA: photoA.path, photoB: photoB.path)
            if separate != 0 { return separate }
            return runResizeCheck()
        } catch {
            fputs("self-test error: \(error)\n", stderr)
            return 1
        }
    }

    private static func runDiskChecks(photoA: String, photoB: String) -> Int32 {
        let fm = FileManager.default
        let share = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-share-self-test-\(UUID().uuidString)")
        defer {
            let originals = (photoA as NSString).deletingLastPathComponent
            let shareID = ShareDisk.identity(share.path)
            let originalID = ShareDisk.identity(originals)
            if share.path.contains(".strider-share-self-test-"), shareID != originalID {
                try? fm.removeItem(at: share)
            }
        }
        var plan = SharePlan.makeDefault()
        plan.dropboxFolder = share.path
        _ = PlanEditing.addFolder("Caustics", parent: nil, plan: &plan)
        _ = PlanEditing.addFolder("Closeups", parent: "Caustics", plan: &plan)
        _ = PlanEditing.addFiles([photoA], to: "Caustics", plan: &plan)
        _ = PlanEditing.addFiles([photoB], to: "Caustics/Closeups", plan: &plan)
        do {
            let first = try ShareDisk.generate(plan: plan)
            if first.createdLinks != 2 { return fail("created \(first.createdLinks)") }
            let link = share.appendingPathComponent("Caustics/Keeper.jpg")
            let dest = try fm.destinationOfSymbolicLink(atPath: link.path)
            if SharePaths.normalize(dest) != SharePaths.normalize(photoA) { return fail("target \(dest)") }
            if ShareDisk.inspect(plan: plan) != .current { return fail("not current") }
            let second = try ShareDisk.generate(plan: plan)
            if second.createdLinks != 0 || second.updatedLinks != 0 { return fail("not idempotent") }
            let beforeA = ShareDisk.identity(photoA)
            let beforeB = ShareDisk.identity(photoB)
            let bytesA = try Data(contentsOf: URL(fileURLWithPath: photoA))
            let bytesB = try Data(contentsOf: URL(fileURLWithPath: photoB))
            let trap = share.appendingPathComponent("Caustics/trap")
            try fm.createSymbolicLink(atPath: trap.path, withDestinationPath: (photoB as NSString).deletingLastPathComponent)
            _ = try ShareDisk.generate(plan: plan)
            if !fm.fileExists(atPath: photoB) { return fail("original deleted") }
            if fm.fileExists(atPath: trap.path) { return fail("stale link kept") }
            var bad = plan
            bad.dropboxFolder = SharePlaces.caustics
            if (try? ShareDisk.generate(plan: bad)) != nil { return fail("generated into pictures") }
            let alias = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-share-alias-\(UUID().uuidString)")
            try fm.createSymbolicLink(atPath: alias.path, withDestinationPath: (photoA as NSString).deletingLastPathComponent)
            var attack = plan
            attack.dropboxFolder = alias.path
            if (try? ShareDisk.generate(plan: attack)) != nil { return fail("generate followed a shortcut onto originals") }
            if (try? ShareDisk.deleteShareFolder(plan: attack)) != nil { return fail("delete followed a shortcut onto originals") }
            if !fm.fileExists(atPath: alias.path) { return fail("delete removed a shortcut that points at originals") }
            unlink(alias.path)
            if ShareDisk.identity(photoA) != beforeA || ShareDisk.identity(photoB) != beforeB { return fail("identity changed") }
            let copies = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-share-copy-\(UUID().uuidString)")
            defer {
                let originals = (photoA as NSString).deletingLastPathComponent
                if copies.path.contains(".strider-share-copy-"), ShareDisk.identity(copies.path) != ShareDisk.identity(originals) {
                    try? fm.removeItem(at: copies)
                }
            }
            if (try? ShareDisk.copyFullFiles(plan: plan, root: share.path)) != nil { return fail("copied into shortcuts") }
            if (try? fm.destinationOfSymbolicLink(atPath: link.path)) == nil { return fail("shortcut replaced by copy") }
            if (try? ShareDisk.copyFullFiles(plan: plan, root: SharePlaces.caustics)) != nil { return fail("copied into pictures") }
            let report = try ShareDisk.copyFullFiles(plan: plan, root: copies.path)
            if report.copied != 2 { return fail("copied \(report.copied)") }
            let copiedFile = copies.appendingPathComponent("Caustics/Keeper.jpg")
            if (try? fm.destinationOfSymbolicLink(atPath: copiedFile.path)) != nil { return fail("full copy is a shortcut") }
            if try Data(contentsOf: copiedFile) != bytesA { return fail("copy bytes") }
            if ShareDisk.identity(photoA) != beforeA || ShareDisk.identity(copiedFile.path) == beforeA { return fail("copy shares the original") }
            let again = try ShareDisk.copyFullFiles(plan: plan, root: copies.path)
            if again.copied != 0 || again.alreadyCurrent != 2 { return fail("recopy \(again.copied) \(again.alreadyCurrent)") }
            try Data("real".utf8).write(to: share.appendingPathComponent("Caustics/note.txt"))
            if (try? ShareDisk.deleteShareFolder(plan: plan)) != nil { return fail("deleted despite real file") }
            if !fm.fileExists(atPath: share.appendingPathComponent("Caustics/Keeper.jpg").path) {
                return fail("refused delete still removed shortcuts")
            }
            if try Data(contentsOf: URL(fileURLWithPath: photoA)) != bytesA { return fail("original bytes changed") }
            unlink(share.appendingPathComponent("Caustics/note.txt").path)
            try ShareDisk.deleteShareFolder(plan: plan)
            if fm.fileExists(atPath: share.path) { return fail("share remains") }
            if !fm.fileExists(atPath: photoA) || !fm.fileExists(atPath: photoB) { return fail("originals gone") }
            if ShareDisk.identity(photoA) != beforeA || ShareDisk.identity(photoB) != beforeB { return fail("identity changed after delete") }
            if try Data(contentsOf: URL(fileURLWithPath: photoA)) != bytesA { return fail("bytes A") }
            if try Data(contentsOf: URL(fileURLWithPath: photoB)) != bytesB { return fail("bytes B") }
            fputs("self-test ok\n", stderr)
            return 0
        } catch {
            fputs("self-test error: \(error)\n", stderr)
            return 1
        }
    }

    private static func runSeparateFolders(photoA: String, photoB: String) -> Int32 {
        let fm = FileManager.default
        let one = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-share-one-\(UUID().uuidString)")
        let two = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-share-two-\(UUID().uuidString)")
        defer {
            let originals = (photoA as NSString).deletingLastPathComponent
            let originalID = ShareDisk.identity(originals)
            for url in [one, two] where url.path.contains(".strider-share-") && ShareDisk.identity(url.path) != originalID {
                try? fm.removeItem(at: url)
            }
        }
        var first = SharePlan.makeDefault()
        var second = SharePlan.makeDefault()
        if first.id == second.id { return fail("share ids match") }
        first.dropboxFolder = one.path
        second.dropboxFolder = two.path
        if PlanEditing.addFolder("A", parent: nil, plan: &first) != nil { return fail("folder A") }
        if PlanEditing.addFolder("B", parent: nil, plan: &second) != nil { return fail("folder B") }
        _ = PlanEditing.addFiles([photoA], to: "A", plan: &first)
        _ = PlanEditing.addFiles([photoB], to: "B", plan: &second)
        let review = ShareDisk.shortcutFolder(named: "Review", taken: [])
        let reviewAgain = ShareDisk.shortcutFolder(named: "Review", taken: [review ?? ""])
        if review?.hasSuffix("/Symfolio shares/Review") != true { return fail("review path \(review ?? "nil")") }
        if reviewAgain?.hasSuffix("/Symfolio shares/Review 2") != true { return fail("review collision \(reviewAgain ?? "nil")") }
        if ShareDisk.shortcutFolder(named: "..", taken: []) != nil { return fail("parent escape") }
        do {
            _ = try ShareDisk.generate(plan: first)
            _ = try ShareDisk.generate(plan: second)
            if ShareDisk.inspect(plan: first) != .current || ShareDisk.inspect(plan: second) != .current {
                return fail("separate folders not current")
            }
            let destA = try fm.destinationOfSymbolicLink(atPath: one.appendingPathComponent("A/Keeper.jpg").path)
            let destB = try fm.destinationOfSymbolicLink(atPath: two.appendingPathComponent("B/Second.jpg").path)
            if SharePaths.normalize(destA) != SharePaths.normalize(photoA) { return fail("first target") }
            if SharePaths.normalize(destB) != SharePaths.normalize(photoB) { return fail("second target") }
            _ = try ShareDisk.generate(plan: first)
            if ShareDisk.inspect(plan: second) != .current { return fail("second folder changed") }
            try ShareDisk.deleteShareFolder(plan: first)
            if fm.fileExists(atPath: one.path) { return fail("first folder remains") }
            if !fm.fileExists(atPath: two.appendingPathComponent("B/Second.jpg").path) { return fail("second shortcut removed") }
            try ShareDisk.deleteShareFolder(plan: second)
            let library = ShareLibrary(
                version: 1,
                activeID: first.id,
                shares: [NamedShare(name: "One", plan: first), NamedShare(name: "Two", plan: second)]
            )
            let data = try JSONEncoder().encode(library)
            let decoded = try JSONDecoder().decode(ShareLibrary.self, from: data)
            if decoded.shares.count != 2 || decoded.activeID != first.id || decoded.shares[1].name != "Two" {
                return fail("library round trip")
            }
            fputs("separate folders ok\n", stderr)
            return 0
        } catch {
            fputs("separate folders error: \(error)\n", stderr)
            return 1
        }
    }

    private static func runResizeCheck() -> Int32 {
        let fm = FileManager.default
        let wide = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-resize-wide-\(UUID().uuidString).jpg")
        let small = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-resize-small-\(UUID().uuidString).jpg")
        let copies = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-share-resize-\(UUID().uuidString)")
        let shortcuts = URL(fileURLWithPath: SharePlaces.home).appendingPathComponent(".strider-share-resize-shortcuts-\(UUID().uuidString)")
        defer {
            let originals = (wide.path as NSString).deletingLastPathComponent
            for url in [wide, small, copies, shortcuts] {
                if ShareDisk.identity(url.path) == ShareDisk.identity(originals) { continue }
                try? fm.removeItem(at: url)
            }
        }
        do {
            try writeJPEG(wide.path, width: 3200, height: 1600)
            try writeJPEG(small.path, width: 800, height: 600)
            let wideBefore = ShareDisk.identity(wide.path)
            let smallBytes = try Data(contentsOf: small)
            var plan = SharePlan.makeDefault()
            plan.dropboxFolder = shortcuts.path
            if PlanEditing.addFolder("Photos", parent: nil, plan: &plan) != nil { return fail("resize folder") }
            _ = PlanEditing.addFiles([wide.path, small.path], to: "Photos", plan: &plan)
            let options = CopyOptions(shrinkLarge: true, convertRaw: false, shrinkThreshold: 0, maxEdge: 2040)
            let report = try ShareDisk.copyFullFiles(plan: plan, root: copies.path, options: options)
            if report.reduced != 1 { return fail("reduced \(report.reduced)") }
            if ShareDisk.identity(wide.path) != wideBefore { return fail("resize changed original") }
            guard let fitted = ShareDisk.pixelSize(copies.appendingPathComponent("Photos/\(wide.lastPathComponent)").path) else {
                return fail("no fitted size")
            }
            if max(fitted.0, fitted.1) != 2040 { return fail("edge \(fitted)") }
            let smallCopy = copies.appendingPathComponent("Photos/\(small.lastPathComponent)")
            if try Data(contentsOf: smallCopy) != smallBytes { return fail("small photo was resized") }
            fputs("resize check ok\n", stderr)
            return 0
        } catch {
            fputs("resize check error: \(error)\n", stderr)
            return 1
        }
    }

    private static func writeJPEG(_ path: String, width: Int, height: Int) throws {
        let colorSpace = CGColorSpaceCreateDeviceRGB()
        guard let context = CGContext(
            data: nil,
            width: width,
            height: height,
            bitsPerComponent: 8,
            bytesPerRow: 0,
            space: colorSpace,
            bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue
        ), let image = context.makeImage() else {
            throw ShareError.copyRefused("Could not make a test image.")
        }
        guard let destination = CGImageDestinationCreateWithURL(URL(fileURLWithPath: path) as CFURL, UTType.jpeg.identifier as CFString, 1, nil) else {
            throw ShareError.copyRefused("Could not make a test image.")
        }
        CGImageDestinationAddImage(destination, image, [kCGImageDestinationLossyCompressionQuality: 0.9] as CFDictionary)
        if !CGImageDestinationFinalize(destination) {
            throw ShareError.copyRefused("Could not make a test image.")
        }
    }

    private static func fail(_ message: String) -> Int32 {
        fputs("self-test failed: \(message)\n", stderr)
        return 1
    }
}

@MainActor
final class Thumbnails: ObservableObject {
    @Published private(set) var images: [String: NSImage] = [:]
    private var queued: Set<String> = []
    private var waiting: [String] = []
    private var active = 0
    private var generation = 0
    private let limit = 4
    private let cacheDir: URL
    private static var placeholders: [String: NSImage] = [:]

    init() {
        let base = FileManager.default.urls(for: .cachesDirectory, in: .userDomainMask).first
            ?? URL(fileURLWithPath: NSTemporaryDirectory())
        cacheDir = base.appendingPathComponent("Striders/thumbs", isDirectory: true)
        try? FileManager.default.createDirectory(at: cacheDir, withIntermediateDirectories: true)
    }

    func reset() {
        generation += 1
        images.removeAll()
        queued.removeAll()
        waiting.removeAll()
    }

    func image(for path: String) -> NSImage {
        images[path] ?? Self.placeholder(path)
    }

    func load(_ path: String, first: Bool = false) {
        if images[path] != nil { return }
        if let index = waiting.firstIndex(of: path) {
            if first, index > 0 {
                waiting.remove(at: index)
                waiting.insert(path, at: 0)
            }
            return
        }
        if queued.contains(path) { return }
        if !SharePaths.isMedia(path) { return }
        var isDir: ObjCBool = false
        if FileManager.default.fileExists(atPath: path, isDirectory: &isDir), isDir.boolValue { return }
        queued.insert(path)
        if first {
            waiting.insert(path, at: 0)
        } else {
            waiting.append(path)
        }
        pump()
    }

    func loadAll(_ paths: [String]) {
        for path in paths {
            load(path)
        }
    }

    func promote(_ paths: [String]) {
        guard !paths.isEmpty else { return }
        var front: [String] = []
        for path in paths {
            guard let index = waiting.firstIndex(of: path) else { continue }
            front.append(waiting.remove(at: index))
        }
        if !front.isEmpty {
            waiting.insert(contentsOf: front, at: 0)
        }
        pump()
    }

    private func pump() {
        let token = generation
        while active < limit, !waiting.isEmpty {
            let path = waiting.removeFirst()
            active += 1
            let cache = cacheDir.appendingPathComponent(Self.cacheKey(path) + ".jpg")
            Task.detached(priority: .userInitiated) {
                let image = Self.produce(path: path, cache: cache)
                await MainActor.run {
                    guard token == self.generation else {
                        self.active -= 1
                        self.pump()
                        return
                    }
                    self.active -= 1
                    self.queued.remove(path)
                    if let image {
                        self.images[path] = image
                    }
                    self.pump()
                }
            }
        }
    }

    private static func placeholder(_ path: String) -> NSImage {
        if let image = placeholders[path] { return image }
        let icon = NSWorkspace.shared.icon(forFile: path)
        icon.size = NSSize(width: 160, height: 160)
        placeholders[path] = icon
        return icon
    }

    nonisolated private static func cacheKey(_ path: String) -> String {
        let attrs = try? FileManager.default.attributesOfItem(atPath: path)
        let modified = (attrs?[.modificationDate] as? Date)?.timeIntervalSince1970 ?? 0
        let size = (attrs?[.size] as? NSNumber)?.int64Value ?? 0
        var hash: UInt64 = 1469598103934665603
        for byte in "\(path)|\(modified)|\(size)".utf8 {
            hash = (hash ^ UInt64(byte)) &* 1099511628211
        }
        return String(hash, radix: 16)
    }

    nonisolated private static func produce(path: String, cache: URL) -> NSImage? {
        if let data = try? Data(contentsOf: cache), let image = NSImage(data: data), image.isValid {
            return image
        }
        let ext = (path as NSString).pathExtension.lowercased()
        let cg: CGImage?
        if SharePlaces.videoExtensions.contains(ext) {
            cg = videoFrame(path)
        } else {
            cg = stillThumbnail(path)
        }
        guard let cg else { return nil }
        let rep = NSBitmapImageRep(cgImage: cg)
        guard let jpeg = rep.representation(using: .jpeg, properties: [.compressionFactor: 0.82]) else {
            return NSImage(cgImage: cg, size: NSSize(width: cg.width, height: cg.height))
        }
        try? jpeg.write(to: cache)
        return NSImage(data: jpeg)
    }

    nonisolated private static func stillThumbnail(_ path: String) -> CGImage? {
        let url = URL(fileURLWithPath: path) as CFURL
        guard let source = CGImageSourceCreateWithURL(url, nil) else { return nil }
        let fast: [CFString: Any] = [
            kCGImageSourceCreateThumbnailFromImageIfAbsent: true,
            kCGImageSourceCreateThumbnailFromImageAlways: false,
            kCGImageSourceThumbnailMaxPixelSize: 360,
            kCGImageSourceCreateThumbnailWithTransform: true,
        ]
        if let image = CGImageSourceCreateThumbnailAtIndex(source, 0, fast as CFDictionary) {
            return image
        }
        let full: [CFString: Any] = [
            kCGImageSourceCreateThumbnailFromImageAlways: true,
            kCGImageSourceThumbnailMaxPixelSize: 240,
            kCGImageSourceCreateThumbnailWithTransform: true,
        ]
        return CGImageSourceCreateThumbnailAtIndex(source, 0, full as CFDictionary)
    }

    nonisolated private static func videoFrame(_ path: String) -> CGImage? {
        let asset = AVURLAsset(url: URL(fileURLWithPath: path))
        let generator = AVAssetImageGenerator(asset: asset)
        generator.appliesPreferredTrackTransform = true
        generator.maximumSize = CGSize(width: 360, height: 360)
        return try? generator.copyCGImage(at: CMTime(seconds: 0.2, preferredTimescale: 600), actualTime: nil)
    }
}

@MainActor
final class ShareStore: ObservableObject {
    @Published var library: ShareLibrary
    @Published var plan: SharePlan
    @Published var entries: [BrowseEntry] = []
    @Published var selectedPictures: Set<String> = []
    @Published var destinationFolder: String?
    @Published var status = "Drag pictures onto a share folder. The originals stay where they are."
    @Published var folderState: ShareFolderState = .absent
    @Published var errorMessage: String?
    @Published var directoryPrompt: DirectoryPrompt?
    @Published var confirmDeleteFolder: String?
    @Published var confirmTakeOutFolder: String?
    @Published var confirmDeleteShare = false
    @Published var confirmRemoveShare = false
    @Published var confirmUpload = false
    @Published var filter = ""
    @Published var newFolderName = ""
    @Published var newShareName = ""
    @Published var uploadOutput = ""
    @Published var uploadRunning = false
    @Published var uploadExpanded = true
    @Published var showIcons: Bool
    @Published var shrinkLargePhotos = UserDefaults.standard.object(forKey: "StriderShare.shrinkLargePhotos") as? Bool ?? true
    @Published var convertRawToJPEG = UserDefaults.standard.object(forKey: "StriderShare.convertRawToJPEG") as? Bool ?? false
    @Published var folderShortcuts = ShareStore.storedFolderShortcuts()
    private static let folderShortcutsKey = "StriderShare.folderShortcuts"
    let thumbs = Thumbnails()

    private var selectionAnchor: String?

    init() {
        showIcons = UserDefaults.standard.object(forKey: "StriderShare.showIcons") as? Bool ?? true
        let loaded = ShareDisk.loadLibrary()
        library = loaded
        plan = loaded.shares.first { $0.plan.id == loaded.activeID }?.plan ?? loaded.shares[0].plan
        if !FileManager.default.fileExists(atPath: plan.browsePath) {
            plan.browsePath = SharePlaces.caustics
            storeActivePlan()
            ShareDisk.saveLibrary(library)
        }
        destinationFolder = plan.folders.first
        refreshBrowse()
        refreshFolderState()
    }

    func setShowIcons(_ value: Bool) {
        showIcons = value
        UserDefaults.standard.set(value, forKey: "StriderShare.showIcons")
    }

    func persist() {
        storeActivePlan()
        ShareDisk.saveLibrary(library)
        refreshFolderState()
    }

    var activeShareName: String {
        library.shares.first { $0.plan.id == plan.id }?.name ?? "Symfolio"
    }

    func selectShare(_ id: String) {
        guard id != plan.id else { return }
        guard library.shares.contains(where: { $0.plan.id == id }) else { return }
        storeActivePlan()
        library.activeID = id
        guard let next = library.shares.first(where: { $0.plan.id == id }) else { return }
        show(next.plan)
        status = "Editing \(activeShareName)."
        ShareDisk.saveLibrary(library)
        refreshFolderState()
        refreshBrowse()
    }

    func createShare() {
        let name = newShareName.trimmingCharacters(in: .whitespacesAndNewlines)
        if name.isEmpty {
            errorMessage = "Type a name for the shortcut folder."
            return
        }
        if name.contains("/") || name.contains(":") || name.hasPrefix(".") {
            errorMessage = "Use a plain name, without slashes."
            return
        }
        if library.shares.contains(where: { $0.name.compare(name, options: [.caseInsensitive]) == .orderedSame }) {
            errorMessage = "A shortcut folder named \(name) is already in the list."
            return
        }
        let taken = library.shares.map(\.plan.dropboxFolder)
        guard let folder = ShareDisk.availableShortcutFolder(named: name, taken: taken) else {
            errorMessage = "That name cannot be used for a folder."
            return
        }
        do {
            try FileManager.default.createDirectory(atPath: SharePlaces.sharesRoot, withIntermediateDirectories: true)
        } catch {
            errorMessage = "Could not create \(SharePlaces.sharesRoot)."
            return
        }
        storeActivePlan()
        var fresh = SharePlan.makeDefault()
        fresh.browsePath = plan.browsePath
        fresh.sortNewest = plan.sortNewest
        fresh.dropboxFolder = folder
        fresh.rcloneRemote = "dropbox:\(name)"
        library.shares.append(NamedShare(name: name, plan: fresh))
        library.activeID = fresh.id
        show(fresh)
        newShareName = ""
        status = "Started \(name). Its shortcuts will go in \(folder). Add pictures, then click Make Dropbox folder."
        ShareDisk.saveLibrary(library)
        refreshFolderState()
        refreshBrowse()
    }

    func removeActiveShare() {
        guard library.shares.count > 1 else { return }
        let name = activeShareName
        library.shares.removeAll { $0.plan.id == plan.id }
        guard let next = library.shares.first else { return }
        library.activeID = next.plan.id
        show(next.plan)
        confirmRemoveShare = false
        status = "Removed \(name) from the list. Its folder on disk, if you made one, is still there."
        ShareDisk.saveLibrary(library)
        refreshFolderState()
        refreshBrowse()
    }

    private func storeActivePlan() {
        guard let index = library.shares.firstIndex(where: { $0.plan.id == plan.id }) else { return }
        library.shares[index].plan = plan
    }

    private func show(_ next: SharePlan) {
        plan = next
        destinationFolder = plan.folders.first
        selectedPictures.removeAll()
        selectionAnchor = nil
        filter = ""
        if !FileManager.default.fileExists(atPath: plan.browsePath) {
            plan.browsePath = SharePlaces.caustics
            storeActivePlan()
        }
    }

    func refreshBrowse() {
        let path = plan.browsePath
        let listed = Browse.list(path)
        entries = listed
        thumbs.reset()
        selectedPictures = selectedPictures.filter { path in listed.contains { $0.path == path } }
        thumbs.loadAll(visibleEntries.filter { !$0.isDirectory && SharePaths.isMedia($0.path) }.map(\.path))
    }

    func prioritizeVisibleThumbs() {
        thumbs.promote(visibleEntries.filter { !$0.isDirectory && SharePaths.isMedia($0.path) }.map(\.path))
    }

    func refreshFolderState() {
        folderState = ShareDisk.inspect(plan: plan)
    }

    var visibleEntries: [BrowseEntry] {
        let query = filter.trimmingCharacters(in: .whitespacesAndNewlines)
        var rows = entries
        if !query.isEmpty {
            rows = rows.filter { $0.name.localizedCaseInsensitiveContains(query) }
        }
        rows.sort { a, b in
            if a.isDirectory != b.isDirectory { return a.isDirectory && !b.isDirectory }
            if plan.sortNewest && !a.isDirectory && !b.isDirectory {
                if a.modified != b.modified { return a.modified > b.modified }
            }
            return a.name.localizedStandardCompare(b.name) == .orderedAscending
        }
        return rows
    }

    func folder(for path: String) -> String? {
        guard let canonical = SharePaths.canonicalFile(path) else { return nil }
        return plan.items.first { $0.id == canonical }?.folder
    }

    func openPlace(_ path: String) {
        guard FileManager.default.fileExists(atPath: path) else {
            status = "That folder is not on this Mac."
            return
        }
        plan.browsePath = path
        filter = ""
        selectedPictures.removeAll()
        persist()
        refreshBrowse()
    }

    func goUp() {
        let parent = (plan.browsePath as NSString).deletingLastPathComponent
        guard SharePaths.isInside(parent, root: SharePlaces.home), parent != plan.browsePath else { return }
        openPlace(parent)
    }

    static func storedFolderShortcuts() -> [String] {
        if UserDefaults.standard.object(forKey: folderShortcutsKey) == nil {
            return [SharePlaces.caustics, SharePlaces.pictures, SharePlaces.animations].map(SharePaths.normalize)
        }
        return (UserDefaults.standard.stringArray(forKey: folderShortcutsKey) ?? []).map(SharePaths.normalize)
    }

    func addFolderShortcut() {
        let chosen = visibleEntries.filter { $0.isDirectory && selectedPictures.contains($0.path) }.map(\.path)
        if chosen.isEmpty {
            chooseFolderShortcut()
            return
        }
        addFolderShortcuts(chosen)
    }

    private func chooseFolderShortcut() {
        let panel = NSOpenPanel()
        panel.canChooseFiles = false
        panel.canChooseDirectories = true
        panel.canCreateDirectories = false
        panel.allowsMultipleSelection = true
        panel.prompt = "Add shortcut"
        panel.message = "Choose a folder to put under Go to folder."
        panel.directoryURL = URL(fileURLWithPath: plan.browsePath)
        guard panel.runModal() == .OK else { return }
        addFolderShortcuts(panel.urls.map(\.path))
    }

    private func addFolderShortcuts(_ rawPaths: [String]) {
        var added: [String] = []
        var already: [String] = []
        var outside: [String] = []
        for raw in rawPaths {
            let path = SharePaths.normalize(raw)
            var isDir: ObjCBool = false
            guard FileManager.default.fileExists(atPath: path, isDirectory: &isDir), isDir.boolValue else { continue }
            let name = SharePaths.placeName(path)
            if !SharePaths.isInside(path, root: SharePlaces.home) {
                outside.append(name)
                continue
            }
            if folderShortcuts.contains(where: { sameShortcut($0, path) }) {
                already.append(name)
                continue
            }
            folderShortcuts.append(path)
            added.append(name)
        }
        if !added.isEmpty { saveFolderShortcuts() }
        var parts: [String] = []
        if added.count == 1 {
            parts.append("Added \(added[0]) to Go to folder.")
        } else if added.count > 1 {
            parts.append("Added \(added.joined(separator: ", ")) to Go to folder.")
        }
        if !already.isEmpty {
            let names = already.joined(separator: ", ")
            parts.append(already.count == 1 ? "\(names) is already there." : "\(names) are already there.")
        }
        if !outside.isEmpty {
            let names = outside.joined(separator: ", ")
            parts.append(outside.count == 1 ? "\(names) is outside your home folder." : "\(names) are outside your home folder.")
        }
        let message = parts.joined(separator: " ")
        if added.isEmpty {
            errorMessage = message.isEmpty ? "Choose a folder inside your home folder." : message
        } else {
            status = message
        }
    }

    func removeFolderShortcut(_ path: String) {
        let name = SharePaths.placeName(path)
        folderShortcuts.removeAll { sameShortcut($0, path) }
        saveFolderShortcuts()
        status = "Removed the \(name) shortcut. That folder remains on this Mac."
    }

    private func saveFolderShortcuts() {
        UserDefaults.standard.set(folderShortcuts, forKey: Self.folderShortcutsKey)
    }

    private func sameShortcut(_ stored: String, _ path: String) -> Bool {
        SharePaths.normalize(stored).compare(SharePaths.normalize(path), options: [.caseInsensitive]) == .orderedSame
    }

    func togglePicture(_ path: String, command: Bool, shift: Bool) {
        let order = visibleEntries.map(\.path)
        if shift, let anchor = selectionAnchor, let start = order.firstIndex(of: anchor), let end = order.firstIndex(of: path) {
            let slice = order[min(start, end)...max(start, end)]
            if command {
                slice.forEach { selectedPictures.insert($0) }
            } else {
                selectedPictures = Set(slice)
            }
        } else if command {
            if selectedPictures.contains(path) { selectedPictures.remove(path) } else { selectedPictures.insert(path) }
            selectionAnchor = path
        } else {
            selectedPictures = [path]
            selectionAnchor = path
        }
    }

    func openEntry(_ entry: BrowseEntry) {
        if entry.isDirectory {
            openPlace(entry.path)
        } else {
            NSWorkspace.shared.open(URL(fileURLWithPath: entry.path))
        }
    }

    func reveal(_ path: String) {
        NSWorkspace.shared.activateFileViewerSelecting([URL(fileURLWithPath: path)])
    }

    func createFolder(subfolder: Bool) {
        let parent = subfolder ? destinationFolder : nil
        if let message = PlanEditing.addFolder(newFolderName, parent: parent, plan: &plan) {
            status = message
            return
        }
        let created = parent.map { SharePaths.join($0, newFolderName.trimmingCharacters(in: .whitespacesAndNewlines)) }
            ?? newFolderName.trimmingCharacters(in: .whitespacesAndNewlines)
        destinationFolder = created
        newFolderName = ""
        status = "Created \(created). Drag pictures onto it."
        persist()
    }

    func askDeleteFolder(_ folder: String) {
        confirmDeleteFolder = folder
    }

    func deleteFolder(_ folder: String) {
        PlanEditing.deleteFolder(folder, plan: &plan)
        if destinationFolder == folder || destinationFolder?.hasPrefix(folder + "/") == true {
            destinationFolder = plan.folders.first
        }
        status = "Removed \(folder) from the list. Pictures were not deleted."
        confirmDeleteFolder = nil
        persist()
    }

    func acceptDrop(providers: [NSItemProvider], folder: String) -> Bool {
        guard plan.folders.contains(folder) else {
            status = "Create a share folder before dropping pictures."
            return false
        }
        destinationFolder = folder
        let custom = providers.filter { $0.hasItemConformingToTypeIdentifier(sharePathsTypeIdentifier) }
        if let provider = custom.first {
            provider.loadDataRepresentation(forTypeIdentifier: sharePathsTypeIdentifier) { data, _ in
                let paths = (data.flatMap { try? JSONDecoder().decode([String].self, from: $0) }) ?? []
                Task { @MainActor in
                    self.receive(paths: paths, folder: folder)
                }
            }
            return true
        }
        let fileProviders = providers.filter { $0.hasItemConformingToTypeIdentifier(UTType.fileURL.identifier) }
        guard !fileProviders.isEmpty else { return false }
        let group = DispatchGroup()
        let box = PathBox()
        for provider in fileProviders {
            group.enter()
            provider.loadItem(forTypeIdentifier: UTType.fileURL.identifier, options: nil) { item, _ in
                if let url = fileURL(fromDrop: item) {
                    box.append(url.path)
                }
                group.leave()
            }
        }
        group.notify(queue: .main) {
            let paths = box.paths
            Task { @MainActor in
                self.receive(paths: paths, folder: folder)
            }
        }
        return true
    }

    func addSelection(to folder: String) {
        receive(paths: Array(selectedPictures), folder: folder)
    }

    func receive(paths: [String], folder: String) {
        var files: [String] = []
        var directories: [String] = []
        for path in paths {
            var isDir: ObjCBool = false
            let exists = FileManager.default.fileExists(atPath: path, isDirectory: &isDir)
            if !exists { continue }
            if isDir.boolValue { directories.append(path) } else { files.append(path) }
        }
        if !files.isEmpty {
            status = PlanEditing.addFiles(files, to: folder, plan: &plan)
            persist()
        }
        if directories.count > 1 {
            status = "Open a folder and drag the files you want."
            return
        }
        guard let directory = directories.first else { return }
        let inside = Browse.filesDirectlyInside(directory)
        if inside.isEmpty {
            status = "No files directly inside \(SharePaths.displayName(directory))."
            return
        }
        if inside.count > 400 {
            status = "\(SharePaths.displayName(directory)) has \(inside.count) files. Open it and drag the ones you want."
            return
        }
        let videos = inside.filter { SharePaths.isVideo($0) }.count
        let photos = inside.filter { SharePaths.isMedia($0) && !SharePaths.isVideo($0) }.count
        directoryPrompt = DirectoryPrompt(
            shareFolder: folder,
            directoryPath: directory,
            directoryName: SharePaths.displayName(directory),
            filePaths: inside,
            photoCount: photos,
            videoCount: videos,
            otherCount: inside.count - photos - videos
        )
    }

    func confirmDirectoryAdd() {
        guard let prompt = directoryPrompt else { return }
        status = PlanEditing.addFiles(prompt.filePaths, to: prompt.shareFolder, plan: &plan)
        directoryPrompt = nil
        persist()
    }

    func removeItem(_ id: String) {
        plan.items.removeAll { $0.id == id }
        status = "Removed the shortcut from the list. The picture is still in Pictures."
        persist()
    }

    func askTakeOutFolder(_ folder: String) {
        confirmTakeOutFolder = folder
    }

    func takeOutFolder(_ folder: String) {
        let count = plan.items.filter { $0.folder == folder }.count
        plan.items.removeAll { $0.folder == folder }
        confirmTakeOutFolder = nil
        let name = SharePaths.displayName(folder)
        status = "Took \(count) file\(count == 1 ? "" : "s") out of \(name). The pictures are still in Pictures."
        persist()
    }

    func copyFullFiles() {
        let panel = NSOpenPanel()
        panel.canChooseFiles = false
        panel.canChooseDirectories = true
        panel.canCreateDirectories = true
        panel.prompt = "Copy files here"
        var message = "This writes a full copy of the shared pictures, using the same folders. Your originals are not moved or deleted, and the shortcut folder is left as shortcuts."
        if shrinkLargePhotos {
            message += " Photos over 5 MB are reduced so the longer side is at most 2040 pixels."
        }
        if convertRawToJPEG {
            message += " RAW files are saved as JPEGs."
        }
        panel.message = message
        panel.directoryURL = URL(fileURLWithPath: SharePlaces.home)
        if panel.runModal() != .OK || panel.url == nil { return }
        guard let url = panel.url else { return }
        do {
            let report = try ShareDisk.copyFullFiles(
                plan: plan,
                root: url.path,
                options: CopyOptions(shrinkLarge: shrinkLargePhotos, convertRaw: convertRawToJPEG)
            )
            status = report.summary
            NSWorkspace.shared.activateFileViewerSelecting([url])
        } catch {
            errorMessage = error.localizedDescription
        }
    }

    func makeDropboxFolder() {
        do {
            let report = try ShareDisk.generate(plan: plan)
            status = report.summary
            refreshFolderState()
        } catch {
            errorMessage = error.localizedDescription
        }
    }

    func clearDialog() {
        errorMessage = nil
        directoryPrompt = nil
        confirmDeleteFolder = nil
        confirmTakeOutFolder = nil
        confirmDeleteShare = false
        confirmRemoveShare = false
        confirmUpload = false
    }

    func deleteDropboxFolder() {
        do {
            try ShareDisk.deleteShareFolder(plan: plan)
            status = "Deleted the Dropbox folder. The list and the original pictures are still here."
            confirmDeleteShare = false
            refreshFolderState()
        } catch {
            confirmDeleteShare = false
            errorMessage = error.localizedDescription
        }
    }

    func chooseDropboxFolder() {
        let panel = NSOpenPanel()
        panel.canChooseFiles = false
        panel.canChooseDirectories = true
        panel.canCreateDirectories = true
        panel.prompt = "Use this folder"
        panel.message = "Choose an empty folder. Symfolio will put shortcuts in it, and you can delete that folder later."
        if panel.runModal() == .OK, let url = panel.url {
            if ShareDisk.protected(url.path) {
                errorMessage = ShareError.protected(url.path).localizedDescription
                return
            }
            plan.dropboxFolder = url.path
            status = "Dropbox folder set to \(url.path)."
            persist()
        }
    }

    var listedBytes: Int64 {
        plan.items.reduce(0) { total, item in
            let attrs = try? FileManager.default.attributesOfItem(atPath: item.sourcePath)
            let size = (attrs?[.size] as? NSNumber)?.int64Value ?? 0
            return total + size
        }
    }

    func dryRun() {
        runRclone(upload: false)
    }

    func upload() {
        confirmUpload = false
        runRclone(upload: true)
    }

    func beginUpload() {
        if let problem = uploadProblem() {
            reportUpload(problem)
            return
        }
        confirmUpload = true
    }

    var uploadReadiness: String {
        if Self.findRclone() == nil {
            return "rclone is not installed, so Upload cannot send files yet."
        }
        if !dropboxRemoteIsConfigured() {
            return "rclone is installed. Sign in to Dropbox once, then click Upload."
        }
        return "Ready to upload to \(plan.rcloneRemote)."
    }

    func signInToDropbox() {
        guard let rclone = Self.findRclone() else {
            reportUpload("rclone is not installed, so Upload cannot send files yet.")
            return
        }
        let name = remoteName.isEmpty ? "dropbox" : remoteName
        uploadExpanded = true
        uploadOutput = "A browser window should open. Sign in to Dropbox and approve access. This does not upload your files.\n"
        let args = dropboxRemoteIsConfigured()
            ? ["config", "reconnect", "\(name):"]
            : ["config", "create", name, "dropbox", "config_is_local", "true"]
        runProcess(rclone, args, success: "Dropbox sign-in finished. You can click Upload.")
    }

    private var remoteName: String {
        plan.rcloneRemote.split(separator: ":", maxSplits: 1).first.map(String.init) ?? ""
    }

    private func dropboxRemoteIsConfigured() -> Bool {
        let name = remoteName
        guard !name.isEmpty else { return false }
        let url = FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent(".config/rclone/rclone.conf")
        guard let text = try? String(contentsOf: url, encoding: .utf8) else { return false }
        return text.contains("[\(name)]")
    }

    private func uploadProblem() -> String? {
        guard case .current = folderState else {
            return "Update the Dropbox folder so it matches the list, then try Upload again."
        }
        guard plan.rcloneRemote.contains(":") else {
            return "The remote should look like dropbox:Symfolio."
        }
        guard Self.findRclone() != nil else {
            return "rclone is not installed, so Upload cannot send files yet."
        }
        guard dropboxRemoteIsConfigured() else {
            return "Dropbox is not signed in yet. Click Sign in to Dropbox, finish the browser prompt, then click Upload."
        }
        return nil
    }

    private func reportUpload(_ text: String) {
        status = text
        uploadOutput = text
        uploadExpanded = true
        DispatchQueue.main.async {
            self.errorMessage = text
        }
    }

    private func runRclone(upload: Bool) {
        if let problem = uploadProblem() {
            reportUpload(problem)
            return
        }
        guard let rclone = Self.findRclone() else { return }
        uploadOutput = ""
        var args = ["copy", "-L", "-v", "--stats", "10s", "--exclude", ".DS_Store", "--exclude", shareMarkerName]
        if !upload { args.append("--dry-run") }
        args.append(contentsOf: [plan.dropboxFolder, plan.rcloneRemote])
        let success = upload ? "Upload finished." : "Dry run finished. Nothing was uploaded."
        runProcess(rclone, args, success: success)
    }

    private func runProcess(_ executable: String, _ arguments: [String], success: String) {
        uploadRunning = true
        uploadExpanded = true
        let process = Process()
        process.executableURL = URL(fileURLWithPath: executable)
        process.arguments = arguments
        let pipe = Pipe()
        process.standardOutput = pipe
        process.standardError = pipe
        pipe.fileHandleForReading.readabilityHandler = { handle in
            let data = handle.availableData
            guard !data.isEmpty, let text = String(data: data, encoding: .utf8) else { return }
            Task { @MainActor in
                self.uploadOutput = String((self.uploadOutput + text).suffix(20_000))
            }
        }
        process.terminationHandler = { process in
            Task { @MainActor in
                self.uploadRunning = false
                if process.terminationStatus == 0 {
                    self.status = success
                } else {
                    self.reportUpload("That step stopped before it finished. The details are in the upload log.")
                }
            }
        }
        do {
            try process.run()
        } catch {
            uploadRunning = false
            reportUpload(error.localizedDescription)
        }
    }

    private static func findRclone() -> String? {
        let bundled = FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent("Library/Application Support/Striders/bin/rclone").path
        for candidate in [bundled, "/opt/homebrew/bin/rclone", "/usr/local/bin/rclone", "/usr/bin/rclone"] {
            if FileManager.default.isExecutableFile(atPath: candidate) { return candidate }
        }
        return nil
    }

    func items(in folder: String) -> [ShareItem] {
        plan.items.filter { $0.folder == folder }.sorted {
            $0.linkName.localizedStandardCompare($1.linkName) == .orderedAscending
        }
    }

    var flatFolders: [(path: String, name: String, depth: Int)] {
        plan.folders.map { folder in
            let depth = folder.split(separator: "/").count - 1
            return (folder, SharePaths.displayName(folder), depth)
        }
    }
}

private func fileURL(fromDrop item: NSSecureCoding?) -> URL? {
    if let url = item as? URL { return url }
    if let nsurl = item as? NSURL { return nsurl as URL }
    if let data = item as? Data {
        return URL(dataRepresentation: data, relativeTo: nil)
    }
    if let text = item as? NSString {
        return URL(fileURLWithPath: text as String)
    }
    return nil
}

final class PathBox: @unchecked Sendable {
    private let lock = NSLock()
    private var storage: [String] = []
    var paths: [String] {
        lock.lock()
        defer { lock.unlock() }
        return storage
    }
    func append(_ path: String) {
        lock.lock()
        storage.append(path)
        lock.unlock()
    }
}

struct ContentView: View {
    @StateObject private var store = ShareStore()
    @State private var showManual = false

    var body: some View {
        VStack(spacing: 0) {
            header
            Divider()
            HSplitView {
                picturePane
                    .frame(minWidth: 460, maxWidth: .infinity, maxHeight: .infinity)
                sharePane
                    .frame(minWidth: 320, idealWidth: 380, maxHeight: .infinity)
            }
            Divider()
            dropboxBar
        }
        .frame(minWidth: 960, minHeight: 640)
        .background(Color(nsColor: .windowBackgroundColor))
        .sheet(isPresented: $showManual) {
            HelpManual()
        }
        .alert(dialogTitle, isPresented: dialogPresented) {
            dialogActions
        } message: {
            Text(dialogMessage)
        }
    }

    private var dialogPresented: Binding<Bool> {
        Binding(
            get: {
                store.errorMessage != nil
                    || store.directoryPrompt != nil
                    || store.confirmDeleteFolder != nil
                    || store.confirmTakeOutFolder != nil
                    || store.confirmDeleteShare
                    || store.confirmRemoveShare
                    || store.confirmUpload
            },
            set: { shown in
                if !shown { store.clearDialog() }
            }
        )
    }

    private var dialogTitle: String {
        if store.errorMessage != nil { return "Could not do that" }
        if store.directoryPrompt != nil { return directoryTitle }
        if store.confirmDeleteFolder != nil { return "Remove this folder from the list?" }
        if store.confirmTakeOutFolder != nil { return takeOutTitle }
        if store.confirmDeleteShare { return "Delete the Dropbox folder?" }
        if store.confirmRemoveShare { return "Remove this shortcut folder from the list?" }
        if store.confirmUpload { return "Upload to \(store.plan.rcloneRemote)?" }
        return "Symfolio"
    }

    private var dialogMessage: String {
        if let message = store.errorMessage { return message }
        if store.directoryPrompt != nil { return directoryMessage }
        if store.confirmDeleteFolder != nil { return deleteFolderMessage }
        if store.confirmTakeOutFolder != nil { return takeOutMessage }
        if store.confirmDeleteShare {
            return "This removes only shortcuts in \(store.plan.dropboxFolder). Original pictures stay where they are. If that folder contains a real file, or is a shortcut to your pictures, nothing is deleted. Files already uploaded to Dropbox are also left as they are."
        }
        if store.confirmRemoveShare {
            return "This takes \(store.activeShareName) out of the menu. The folder on disk stays, and the original pictures stay. Click Delete Dropbox folder first if you also want those shortcuts removed."
        }
        if store.confirmUpload {
            return "rclone will copy the real files, following the shortcuts. Your local pictures are not moved."
        }
        return ""
    }

    @ViewBuilder
    private var dialogActions: some View {
        if store.errorMessage != nil {
            Button("OK", role: .cancel) {}
        } else if store.directoryPrompt != nil {
            Button("Add \(store.directoryPrompt?.filePaths.count ?? 0)") { store.confirmDirectoryAdd() }
            Button("Cancel", role: .cancel) {}
        } else if store.confirmDeleteFolder != nil {
            Button("Remove from list", role: .destructive) {
                if let folder = store.confirmDeleteFolder { store.deleteFolder(folder) }
            }
            Button("Cancel", role: .cancel) {}
        } else if store.confirmTakeOutFolder != nil {
            Button("Take all out", role: .destructive) {
                if let folder = store.confirmTakeOutFolder { store.takeOutFolder(folder) }
            }
            Button("Cancel", role: .cancel) {}
        } else if store.confirmDeleteShare {
            Button("Delete shortcut folder", role: .destructive) { store.deleteDropboxFolder() }
            Button("Cancel", role: .cancel) {}
        } else if store.confirmRemoveShare {
            Button("Remove from list", role: .destructive) { store.removeActiveShare() }
            Button("Cancel", role: .cancel) {}
        } else if store.confirmUpload {
            Button("Upload") { store.upload() }
            Button("Cancel", role: .cancel) {}
        }
    }

    private var takeOutTitle: String {
        let count = store.plan.items.filter { $0.folder == store.confirmTakeOutFolder }.count
        let name = SharePaths.displayName(store.confirmTakeOutFolder ?? "")
        return "Take \(count) file\(count == 1 ? "" : "s") out of \(name)?"
    }

    private var takeOutMessage: String {
        "The pictures stay where they are. Folders inside this one stay on the list."
    }

    private var deleteFolderMessage: String {
        guard let folder = store.confirmDeleteFolder else { return "" }
        let nested = store.plan.folders.filter { $0.hasPrefix(folder + "/") }.count
        if nested == 0 {
            return "The pictures stay where they are. Only the list changes."
        }
        return "This also removes \(nested) folder\(nested == 1 ? "" : "s") inside it from the list. The pictures stay where they are."
    }

    private var directoryTitle: String {
        guard let prompt = store.directoryPrompt else { return "" }
        return "Add everything in \(prompt.directoryName)?"
    }

    private var directoryMessage: String {
        guard let prompt = store.directoryPrompt else { return "" }
        var parts: [String] = []
        if prompt.photoCount > 0 { parts.append("\(prompt.photoCount) picture\(prompt.photoCount == 1 ? "" : "s")") }
        if prompt.videoCount > 0 { parts.append("\(prompt.videoCount) video\(prompt.videoCount == 1 ? "" : "s")") }
        if prompt.otherCount > 0 { parts.append("\(prompt.otherCount) other file\(prompt.otherCount == 1 ? "" : "s")") }
        let kinds = parts.joined(separator: ", ")
        return "\(kinds) will be added to \(prompt.shareFolder). Files in subfolders are not included. Nothing is copied."
    }

    private var header: some View {
        HStack(alignment: .center, spacing: 12) {
            VStack(alignment: .leading, spacing: 2) {
                Text("Symfolio")
                    .font(.title2)
                Text("Each shortcut folder has its own list. Make Dropbox folder writes that list as shortcuts. Deleting the folder removes the shortcuts only.")
                    .foregroundStyle(.secondary)
            }
            Spacer()
            Text(summary)
                .foregroundStyle(.secondary)
                .monospacedDigit()
            Button {
                showManual = true
            } label: {
                Label("Help", systemImage: "questionmark.circle")
            }
            .buttonStyle(.bordered)
            .keyboardShortcut("?", modifiers: [.command])
            .help("Open the manual")
        }
        .padding(.horizontal, 16)
        .padding(.vertical, 12)
    }

    private var summary: String {
        let count = store.plan.items.count
        let bytes = ByteCountFormatter.string(fromByteCount: store.listedBytes, countStyle: .file)
        return "\(count) file\(count == 1 ? "" : "s") · \(bytes)"
    }

    private var picturePane: some View {
        VStack(spacing: 0) {
            browserBar
            if store.visibleEntries.isEmpty {
                ContentUnavailableView(
                    "Nothing to show",
                    systemImage: "photo",
                    description: Text("This folder is empty.")
                )
            } else if store.showIcons {
                ScrollView {
                    LazyVGrid(columns: [GridItem(.adaptive(minimum: 148), spacing: 12)], spacing: 12) {
                        ForEach(store.visibleEntries) { entry in
                            PictureCell(entry: entry, store: store)
                        }
                    }
                    .padding(12)
                }
            } else {
                ScrollView {
                    LazyVStack(alignment: .leading, spacing: 0) {
                        HStack(spacing: 8) {
                            Text("Name").frame(maxWidth: .infinity, alignment: .leading)
                            Text("In share").frame(width: 110, alignment: .leading)
                            Text("Size").frame(width: 72, alignment: .trailing)
                            Text("Date").frame(width: 132, alignment: .trailing)
                        }
                        .font(.caption)
                        .foregroundStyle(.secondary)
                        .padding(.horizontal, 8)
                        .padding(.vertical, 4)
                        ForEach(store.visibleEntries) { entry in
                            PictureListRow(entry: entry, store: store)
                            Divider()
                        }
                    }
                    .padding(.horizontal, 8)
                    .padding(.bottom, 8)
                }
            }
        }
    }

    private var browserBar: some View {
        VStack(spacing: 0) {
            HStack(spacing: 8) {
                Button(action: store.goUp) {
                    Image(systemName: "chevron.left")
                }
                .buttonStyle(.bordered)
                .controlSize(.small)
                .disabled(!canGoUp)
                .keyboardShortcut(.upArrow, modifiers: [.command])
                .help("Enclosing folder")
                Spacer(minLength: 8)
                viewPicker
                sortMenu
                Button(action: store.refreshBrowse) {
                    Image(systemName: "arrow.clockwise")
                }
                .buttonStyle(.bordered)
                .controlSize(.small)
                .keyboardShortcut("r", modifiers: [.command])
                .help("Reload this folder and its previews after you edit a file")
            }
            .padding(.horizontal, 10)
            .padding(.vertical, 8)
            folderShortcutBar
                .padding(.horizontal, 10)
                .padding(.bottom, 8)
            Divider()
            HStack(spacing: 8) {
                ScrollView(.horizontal, showsIndicators: false) {
                    pathCrumbs
                }
                .frame(height: 22)
                if !store.selectedPictures.isEmpty, let folder = store.destinationFolder {
                    Button("Add \(store.selectedPictures.count) to \(SharePaths.displayName(folder))") {
                        store.addSelection(to: folder)
                    }
                    .buttonStyle(.borderedProminent)
                    .controlSize(.small)
                    .keyboardShortcut(.return, modifiers: [])
                    .lineLimit(1)
                }
                searchField
            }
            .padding(.horizontal, 10)
            .padding(.vertical, 5)
        }
        .fixedSize(horizontal: false, vertical: true)
        .background(Color(nsColor: .windowBackgroundColor))
        .onChange(of: store.filter) { _, _ in store.prioritizeVisibleThumbs() }
        .onChange(of: store.plan.sortNewest) { _, _ in store.prioritizeVisibleThumbs() }
    }

    private var canGoUp: Bool {
        let parent = (store.plan.browsePath as NSString).deletingLastPathComponent
        return parent != store.plan.browsePath && SharePaths.isInside(parent, root: SharePlaces.home)
    }

    private var folderShortcutBar: some View {
        VStack(alignment: .leading, spacing: 6) {
            Text("Go to folder:")
                .font(.callout)
                .foregroundStyle(.secondary)
            LazyVGrid(
                columns: [GridItem(.adaptive(minimum: 108, maximum: 180), spacing: 6)],
                alignment: .leading,
                spacing: 6
            ) {
                ForEach(store.folderShortcuts, id: \.self) { path in
                    shortcutButton(path)
                }
                Button {
                    store.addFolderShortcut()
                } label: {
                    Label("Add folder", systemImage: "plus")
                        .frame(maxWidth: .infinity)
                }
                .buttonStyle(.bordered)
                .controlSize(.small)
                .help("Select a folder in the list, then click here. With no folder selected, this opens a window so you can choose one.")
            }
            .fixedSize(horizontal: false, vertical: true)
        }
        .fixedSize(horizontal: false, vertical: true)
    }

    private func shortcutButton(_ path: String) -> some View {
        Button {
            store.openPlace(path)
        } label: {
            Text(shortcutTitle(path))
                .lineLimit(1)
                .truncationMode(.middle)
        }
        .buttonStyle(.bordered)
        .controlSize(.small)
        .tint(activeShortcut == SharePaths.normalize(path) ? Color.accentColor : nil)
        .frame(maxWidth: .infinity)
        .help(path)
        .contextMenu {
            Button("Delete shortcut") { store.removeFolderShortcut(path) }
        }
    }

    private var activeShortcut: String? {
        let path = SharePaths.normalize(store.plan.browsePath)
        return store.folderShortcuts
            .map(SharePaths.normalize)
            .filter { SharePaths.isInside(path, root: $0) }
            .max { $0.count < $1.count }
    }

    private func shortcutTitle(_ path: String) -> String {
        let name = SharePaths.placeName(path)
        let duplicates = store.folderShortcuts.filter { SharePaths.placeName($0) == name }
        guard duplicates.count > 1 else { return name }
        let parent = SharePaths.placeName((path as NSString).deletingLastPathComponent)
        return "\(name) (\(parent))"
    }

    private var searchField: some View {
        HStack(spacing: 4) {
            Image(systemName: "magnifyingglass")
                .foregroundStyle(.secondary)
                .font(.system(size: 11))
            TextField("Search", text: $store.filter)
                .textFieldStyle(.plain)
                .font(.callout)
            if !store.filter.isEmpty {
                Button {
                    store.filter = ""
                } label: {
                    Image(systemName: "xmark.circle.fill")
                        .foregroundStyle(.secondary)
                }
                .buttonStyle(.plain)
                .help("Clear search")
            }
        }
        .padding(.horizontal, 6)
        .padding(.vertical, 3)
        .frame(minWidth: 140, idealWidth: 180, maxWidth: 220)
        .background(Color(nsColor: .textBackgroundColor), in: RoundedRectangle(cornerRadius: 6, style: .continuous))
        .overlay(
            RoundedRectangle(cornerRadius: 6, style: .continuous)
                .stroke(Color(nsColor: .separatorColor), lineWidth: 1)
        )
    }

    private var viewPicker: some View {
        Picker("View", selection: Binding(
            get: { store.showIcons },
            set: { store.setShowIcons($0) }
        )) {
            Image(systemName: "square.grid.2x2").tag(true)
            Image(systemName: "list.bullet").tag(false)
        }
        .pickerStyle(.segmented)
        .controlSize(.small)
        .labelsHidden()
        .frame(width: 68)
        .help("Icons or list")
    }

    private var sortMenu: some View {
        Menu {
            Button {
                store.plan.sortNewest = true
                store.persist()
            } label: {
                sortChoice("Newest", chosen: store.plan.sortNewest)
            }
            Button {
                store.plan.sortNewest = false
                store.persist()
            } label: {
                sortChoice("Name", chosen: !store.plan.sortNewest)
            }
        } label: {
            Image(systemName: "arrow.up.arrow.down")
        }
        .menuStyle(.borderedButton)
        .controlSize(.small)
        .menuIndicator(.hidden)
        .fixedSize()
        .help(store.plan.sortNewest ? "Sorted by newest" : "Sorted by name")
    }

    private func sortChoice(_ title: String, chosen: Bool) -> some View {
        HStack {
            Image(systemName: "checkmark")
                .opacity(chosen ? 1 : 0)
            Text(title)
        }
    }

    private var pathCrumbs: some View {
        HStack(spacing: 4) {
            let crumbs = browseCrumbs
            ForEach(Array(crumbs.enumerated()), id: \.element.path) { index, crumb in
                if index > 0 {
                    Image(systemName: "chevron.right")
                        .font(.system(size: 8, weight: .bold))
                        .foregroundStyle(.tertiary)
                }
                if index == crumbs.count - 1 {
                    Text(crumb.title)
                        .font(.callout)
                        .lineLimit(1)
                } else {
                    Button(crumb.title) { store.openPlace(crumb.path) }
                        .buttonStyle(.borderless)
                        .font(.callout)
                        .foregroundStyle(.secondary)
                        .help(crumb.path)
                }
            }
        }
    }

    private var browseCrumbs: [(title: String, path: String)] {
        let path = SharePaths.normalize(store.plan.browsePath)
        let home = SharePaths.normalize(SharePlaces.home)
        guard SharePaths.isInside(path, root: home) else {
            return [(crumbTitle(path), path)]
        }
        var crumbs = [(crumbTitle(home), home)]
        if path == home { return crumbs }
        let relative = String(path.dropFirst(home.count + 1))
        var built = home
        for part in relative.split(separator: "/") where part != "." && part != ".." {
            built = (built as NSString).appendingPathComponent(String(part))
            crumbs.append((crumbTitle(built), built))
        }
        return crumbs
    }

    private func crumbTitle(_ path: String) -> String {
        SharePaths.placeName(path)
    }

    private var sharePane: some View {
        VStack(spacing: 0) {
            HStack {
                VStack(alignment: .leading, spacing: 2) {
                    Text("Share folders")
                        .font(.headline)
                    Text("Inside \(store.activeShareName)")
                        .font(.caption)
                        .foregroundStyle(.secondary)
                        .lineLimit(1)
                }
                Spacer()
            }
            .padding(.horizontal, 12)
            .padding(.top, 10)
            HStack(spacing: 8) {
                TextField("New folder name", text: $store.newFolderName)
                    .textFieldStyle(.roundedBorder)
                    .onSubmit { store.createFolder(subfolder: false) }
                Button("New folder") { store.createFolder(subfolder: false) }
                    .help("Adds a folder inside the shortcut folder you are editing")
                Button("Subfolder") { store.createFolder(subfolder: true) }
                    .disabled(store.destinationFolder == nil || store.newFolderName.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty)
                    .help("Creates the new folder inside the selected share folder")
            }
            .padding(12)
            if store.plan.folders.isEmpty {
                ContentUnavailableView(
                    "No share folders yet",
                    systemImage: "folder",
                    description: Text("Name a folder, then drag pictures onto it.")
                )
            } else {
                ScrollView {
                    LazyVStack(alignment: .leading, spacing: 8) {
                        ForEach(store.flatFolders, id: \.path) { folder in
                            FolderBlock(path: folder.path, name: folder.name, depth: folder.depth, store: store)
                        }
                    }
                    .padding(.horizontal, 12)
                    .padding(.bottom, 12)
                }
            }
        }
        .background(Color(nsColor: .controlBackgroundColor))
    }

    private var shareSelection: Binding<String> {
        Binding(
            get: { store.plan.id },
            set: { store.selectShare($0) }
        )
    }

    private var dropboxBar: some View {
        VStack(alignment: .leading, spacing: 8) {
            HStack(spacing: 8) {
                Text("Shortcut folders")
                    .font(.headline)
                Picker("Shortcut folder", selection: shareSelection) {
                    ForEach(store.library.shares) { share in
                        Text(share.name).tag(share.plan.id)
                    }
                }
                .pickerStyle(.menu)
                .labelsHidden()
                .frame(maxWidth: 240)
                TextField("New name", text: $store.newShareName)
                    .textFieldStyle(.roundedBorder)
                    .frame(width: 160)
                    .onSubmit { store.createShare() }
                Button("New shortcut folder") { store.createShare() }
                    .disabled(store.newShareName.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty)
                    .help("Starts another list. Its shortcuts go in their own folder and do not change the others.")
                Spacer()
                if store.library.shares.count > 1 {
                    Button("Remove from list") { store.confirmRemoveShare = true }
                        .help("Takes this shortcut folder out of the menu. The folder on disk stays.")
                }
            }
            HStack(spacing: 16) {
                Toggle("Shrink photos over 5 MB", isOn: Binding(
                    get: { store.shrinkLargePhotos },
                    set: {
                        store.shrinkLargePhotos = $0
                        UserDefaults.standard.set($0, forKey: "StriderShare.shrinkLargePhotos")
                    }
                ))
                .toggleStyle(.checkbox)
                .controlSize(.small)
                .help("When copying, photos larger than 5 MB are saved so the longer side is at most 2040 pixels. Originals are not changed.")
                Toggle("Convert RAW to JPEG", isOn: Binding(
                    get: { store.convertRawToJPEG },
                    set: {
                        store.convertRawToJPEG = $0
                        UserDefaults.standard.set($0, forKey: "StriderShare.convertRawToJPEG")
                    }
                ))
                .toggleStyle(.checkbox)
                .controlSize(.small)
                .help("When copying, RAW files become JPEGs whose longer side is at most 2040 pixels. Originals are not changed.")
                Spacer()
            }
            HStack(alignment: .center, spacing: 12) {
                VStack(alignment: .leading, spacing: 2) {
                    Text(folderStateLine)
                    Text(store.plan.dropboxFolder)
                        .font(.callout)
                        .foregroundStyle(.secondary)
                        .lineLimit(1)
                        .truncationMode(.middle)
                    Text(store.status)
                        .font(.callout)
                        .fixedSize(horizontal: false, vertical: true)
                }
                Spacer()
                Button("Copy full files") { store.copyFullFiles() }
                    .disabled(store.plan.items.isEmpty)
                    .help("Writes real copies into a folder you choose. Originals stay where they are.")
                Button("Choose folder") { store.chooseDropboxFolder() }
                if case .absent = store.folderState {
                    EmptyView()
                } else if case .foreign = store.folderState {
                    EmptyView()
                } else {
                    Button("Show in Finder") { store.reveal(store.plan.dropboxFolder) }
                    Button("Delete Dropbox folder") { store.confirmDeleteShare = true }
                }
                Button(makeTitle) { store.makeDropboxFolder() }
                    .buttonStyle(.borderedProminent)
                    .disabled(store.plan.items.isEmpty)
                    .help("Writes shortcuts into the Dropbox folder. Pictures are not copied.")
            }
            DisclosureGroup("Upload with rclone", isExpanded: $store.uploadExpanded) {
                VStack(alignment: .leading, spacing: 8) {
                    Text(store.uploadReadiness)
                        .font(.callout)
                        .fixedSize(horizontal: false, vertical: true)
                    TextField("Remote", text: $store.plan.rcloneRemote)
                        .textFieldStyle(.roundedBorder)
                        .onSubmit { store.persist() }
                    HStack {
                        Button("Sign in to Dropbox") { store.signInToDropbox() }
                            .disabled(store.uploadRunning)
                        Button("Dry run") { store.dryRun() }
                            .disabled(store.uploadRunning)
                        Button("Upload") { store.beginUpload() }
                            .disabled(store.uploadRunning)
                    }
                    if !store.uploadOutput.isEmpty {
                        ScrollView {
                            Text(store.uploadOutput)
                                .font(.system(size: 11, design: .monospaced))
                                .frame(maxWidth: .infinity, alignment: .leading)
                                .textSelection(.enabled)
                        }
                        .frame(height: 120)
                    }
                }
                .padding(.top, 6)
            }
        }
        .padding(12)
    }

    private var makeTitle: String {
        switch store.folderState {
        case .absent, .foreign:
            return "Make Dropbox folder"
        case .current, .stale:
            return "Update Dropbox folder"
        }
    }

    private var folderStateLine: String {
        switch store.folderState {
        case .absent:
            return "No Dropbox folder yet"
        case .current:
            return "Dropbox folder matches this list"
        case .stale:
            return "The list has changed since the Dropbox folder was made"
        case .foreign:
            return "That folder is not an empty Symfolio shortcut folder"
        }
    }
}

struct PictureCell: View {
    let entry: BrowseEntry
    @ObservedObject var store: ShareStore
    @ObservedObject private var thumbs: Thumbnails

    init(entry: BrowseEntry, store: ShareStore) {
        self.entry = entry
        self.store = store
        _thumbs = ObservedObject(wrappedValue: store.thumbs)
    }

    private var selected: Bool { store.selectedPictures.contains(entry.path) }

    var body: some View {
        VStack(alignment: .leading, spacing: 6) {
            ZStack(alignment: .topLeading) {
                Image(nsImage: thumbs.image(for: entry.path))
                    .resizable()
                    .interpolation(.medium)
                    .aspectRatio(contentMode: .fit)
                    .frame(maxWidth: .infinity, minHeight: 96, maxHeight: 110)
                    .padding(6)
                    .id(ObjectIdentifier(thumbs.image(for: entry.path)))
                if let folder = store.folder(for: entry.path) {
                    Text(SharePaths.displayName(folder))
                        .font(.caption2)
                        .padding(.horizontal, 5)
                        .padding(.vertical, 2)
                        .background(.thinMaterial, in: Capsule())
                        .padding(4)
                }
            }
            .frame(maxWidth: .infinity)
            .background(Color(nsColor: .controlBackgroundColor))
            Text(entry.name)
                .font(.callout)
                .lineLimit(2)
            Text(entry.isDirectory ? "Folder" : entry.fileDetail)
                .font(.caption)
                .foregroundStyle(.secondary)
        }
        .padding(6)
        .background(selected ? Color.accentColor.opacity(0.16) : Color.clear)
        .overlay(
            RoundedRectangle(cornerRadius: 6)
                .stroke(selected ? Color.accentColor : Color(nsColor: .separatorColor), lineWidth: selected ? 2 : 1)
        )
        .overlay(MediaInteractionOverlay(path: entry.path, store: store, onOpen: { store.openEntry(entry) }, onIdleClick: { command, shift in
            store.togglePicture(entry.path, command: command, shift: shift)
        }))
        .contextMenu { entry.fileMenu(store: store) }
        .onAppear { thumbs.load(entry.path, first: true) }
    }
}

struct PictureListRow: View {
    let entry: BrowseEntry
    @ObservedObject var store: ShareStore
    @ObservedObject private var thumbs: Thumbnails

    init(entry: BrowseEntry, store: ShareStore) {
        self.entry = entry
        self.store = store
        _thumbs = ObservedObject(wrappedValue: store.thumbs)
    }

    private var selected: Bool { store.selectedPictures.contains(entry.path) }

    var body: some View {
        HStack(spacing: 8) {
            Image(nsImage: thumbs.image(for: entry.path))
                .resizable()
                .interpolation(.medium)
                .aspectRatio(contentMode: .fit)
                .frame(width: 28, height: 28)
                .id(ObjectIdentifier(thumbs.image(for: entry.path)))
            Text(entry.name)
                .lineLimit(1)
                .frame(maxWidth: .infinity, alignment: .leading)
            Text(entry.isDirectory ? "" : (store.folder(for: entry.path).map(SharePaths.displayName) ?? ""))
                .lineLimit(1)
                .foregroundStyle(.secondary)
                .frame(width: 110, alignment: .leading)
            Text(entry.isDirectory ? "Folder" : entry.fileDetail)
                .foregroundStyle(.secondary)
                .frame(width: 72, alignment: .trailing)
            Text(entry.modified == .distantPast ? "" : entry.modified.formatted(date: .abbreviated, time: .shortened))
                .foregroundStyle(.secondary)
                .frame(width: 132, alignment: .trailing)
        }
        .padding(.horizontal, 8)
        .padding(.vertical, 4)
        .background(selected ? Color.accentColor.opacity(0.16) : Color.clear)
        .overlay(MediaInteractionOverlay(path: entry.path, store: store, onOpen: { store.openEntry(entry) }, onIdleClick: { command, shift in
            store.togglePicture(entry.path, command: command, shift: shift)
        }))
        .contextMenu { entry.fileMenu(store: store) }
        .onAppear { thumbs.load(entry.path, first: true) }
    }
}

private extension BrowseEntry {
    var fileDetail: String {
        let size = ByteCountFormatter.string(fromByteCount: size, countStyle: .file)
        if SharePaths.isVideo(path) { return "Video · \(size)" }
        let ext = SharePaths.extensionOf(path)
        if !SharePaths.isMedia(path), !ext.isEmpty { return "\(ext.uppercased()) · \(size)" }
        return size
    }

    @MainActor
    @ViewBuilder
    func fileMenu(store: ShareStore) -> some View {
        Button(isDirectory ? "Open folder" : "Open") { store.openEntry(self) }
        Button("Reveal in Finder") { store.reveal(path) }
        if !isDirectory {
            Divider()
            if store.plan.folders.isEmpty {
                Button("Create a share folder first") {}.disabled(true)
            }
            ForEach(store.plan.folders, id: \.self) { folder in
                Button("Add to \(folder)") {
                    store.receive(paths: [path], folder: folder)
                }
            }
        }
    }
}

struct MediaInteractionOverlay: NSViewRepresentable {
    var path: String
    var store: ShareStore
    var onOpen: () -> Void
    var onIdleClick: (Bool, Bool) -> Void

    func makeNSView(context: Context) -> MediaInteractionView {
        let view = MediaInteractionView()
        apply(view)
        return view
    }

    func updateNSView(_ view: MediaInteractionView, context: Context) {
        apply(view)
    }

    private func apply(_ view: MediaInteractionView) {
        view.path = path
        view.onOpen = onOpen
        view.selectedPaths = { store.selectedPictures }
        view.onSelect = onIdleClick
    }
}

final class MediaInteractionView: NSView, NSDraggingSource {
    var path = ""
    var onOpen: (() -> Void)?
    var onSelect: ((Bool, Bool) -> Void)?
    var selectedPaths: (() -> Set<String>)?
    private var down: NSPoint?
    private var didDrag = false

    override func hitTest(_ point: NSPoint) -> NSView? {
        guard let event = window?.currentEvent else { return nil }
        switch event.type {
        case .leftMouseDown, .leftMouseDragged, .leftMouseUp:
            return super.hitTest(point)
        default:
            return nil
        }
    }

    override func mouseDown(with event: NSEvent) {
        down = convert(event.locationInWindow, from: nil)
        didDrag = false
        if event.clickCount >= 2 {
            onOpen?()
        }
    }

    override func mouseDragged(with event: NSEvent) {
        guard let down, !didDrag else { return }
        let loc = convert(event.locationInWindow, from: nil)
        guard hypot(loc.x - down.x, loc.y - down.y) > 4 else { return }
        let selected = selectedPaths?() ?? []
        let paths = selected.contains(path) ? Array(selected) : [path]
        guard !paths.isEmpty else { return }
        didDrag = true
        let items = paths.map { itemPath -> NSDraggingItem in
            let item = NSDraggingItem(pasteboardWriter: NSURL(fileURLWithPath: itemPath))
            let icon = NSWorkspace.shared.icon(forFile: itemPath)
            icon.size = NSSize(width: 48, height: 48)
            item.setDraggingFrame(NSRect(x: 0, y: 0, width: 48, height: 48), contents: icon)
            return item
        }
        beginDraggingSession(with: items, event: event, source: self)
    }

    override func mouseUp(with event: NSEvent) {
        if !didDrag, event.clickCount < 2 {
            onSelect?(event.modifierFlags.contains(.command), event.modifierFlags.contains(.shift))
        }
        down = nil
        didDrag = false
    }

    func draggingSession(_ session: NSDraggingSession, sourceOperationMaskFor context: NSDraggingContext) -> NSDragOperation {
        .copy
    }
}

struct FolderDropOverlay: NSViewRepresentable {
    var onDrop: ([String]) -> Void
    var onHover: (Bool) -> Void

    func makeNSView(context: Context) -> FolderDropView {
        let view = FolderDropView()
        view.onDropPaths = onDrop
        view.onHover = onHover
        return view
    }

    func updateNSView(_ view: FolderDropView, context: Context) {
        view.onDropPaths = onDrop
        view.onHover = onHover
    }
}

final class FolderDropView: NSView {
    var onDropPaths: (([String]) -> Void)?
    var onHover: ((Bool) -> Void)?

    override init(frame frameRect: NSRect) {
        super.init(frame: frameRect)
        registerForDraggedTypes([.fileURL])
    }

    required init?(coder: NSCoder) {
        fatalError("FolderDropView is created in code")
    }

    override func hitTest(_ point: NSPoint) -> NSView? {
        // The drag pasteboard keeps file URLs after a drop. Treating that as an
        // active drag made this invisible layer swallow every later click.
        guard isLiveFileDrag else { return nil }
        return super.hitTest(point)
    }

    private var isLiveFileDrag: Bool {
        let event = window?.currentEvent ?? NSApp.currentEvent
        switch event?.type {
        case .leftMouseDragged, .rightMouseDragged, .otherMouseDragged:
            return NSPasteboard(name: .drag).canReadObject(
                forClasses: [NSURL.self],
                options: [.urlReadingFileURLsOnly: true]
            )
        default:
            return false
        }
    }

    override func draggingEntered(_ sender: NSDraggingInfo) -> NSDragOperation {
        onHover?(true)
        return fileDrag(sender) ? .copy : []
    }

    override func draggingUpdated(_ sender: NSDraggingInfo) -> NSDragOperation {
        fileDrag(sender) ? .copy : []
    }

    override func draggingExited(_ sender: NSDraggingInfo?) {
        onHover?(false)
    }

    override func performDragOperation(_ sender: NSDraggingInfo) -> Bool {
        onHover?(false)
        let options: [NSPasteboard.ReadingOptionKey: Any] = [.urlReadingFileURLsOnly: true]
        guard let urls = sender.draggingPasteboard.readObjects(forClasses: [NSURL.self], options: options) as? [URL], !urls.isEmpty else {
            return false
        }
        onDropPaths?(urls.map(\.path))
        return true
    }

    private func fileDrag(_ sender: NSDraggingInfo) -> Bool {
        sender.draggingPasteboard.canReadObject(forClasses: [NSURL.self], options: [.urlReadingFileURLsOnly: true])
    }
}

struct FolderBlock: View {
    let path: String
    let name: String
    let depth: Int
    @ObservedObject var store: ShareStore
    @State private var targeted = false

    private var selected: Bool { store.destinationFolder == path }

    var body: some View {
        VStack(alignment: .leading, spacing: 4) {
            HStack(spacing: 6) {
                HStack(spacing: 6) {
                    Image(systemName: "folder")
                        .foregroundStyle(targeted ? Color.accentColor : Color.secondary)
                    Text(name)
                        .fontWeight(selected ? .semibold : .regular)
                        .lineLimit(1)
                    Spacer(minLength: 4)
                    Text("\(store.items(in: path).count)")
                        .foregroundStyle(.secondary)
                        .monospacedDigit()
                }
                .contentShape(Rectangle())
                .onTapGesture { store.destinationFolder = path }
                if !store.items(in: path).isEmpty {
                    Button("Take all out") { store.askTakeOutFolder(path) }
                        .buttonStyle(.borderless)
                        .help("Removes the pictures listed in this folder. Pictures in folders inside it stay. Originals are not deleted.")
                }
                Button("Remove") { store.askDeleteFolder(path) }
                    .buttonStyle(.borderless)
                    .foregroundStyle(.secondary)
                    .help("Removes this folder from the list. Pictures on this Mac stay where they are.")
            }
            if store.items(in: path).isEmpty {
                Text("Drop pictures here")
                    .font(.callout)
                    .foregroundStyle(.secondary)
                    .padding(.bottom, 4)
            } else {
                ForEach(store.items(in: path)) { item in
                    HStack(spacing: 6) {
                        Image(systemName: SharePaths.symbolName(item.sourcePath))
                            .foregroundStyle(.secondary)
                        VStack(alignment: .leading, spacing: 0) {
                            Text(item.linkName)
                                .lineLimit(1)
                            if !FileManager.default.fileExists(atPath: item.sourcePath) {
                                Text("Original missing")
                                    .font(.caption)
                                    .foregroundStyle(.red)
                            }
                        }
                        .frame(maxWidth: .infinity, alignment: .leading)
                        .overlay(
                            MediaInteractionOverlay(
                                path: item.sourcePath,
                                store: store,
                                onOpen: { store.reveal(item.sourcePath) },
                                onIdleClick: { _, _ in store.destinationFolder = path }
                            )
                        )
                        Button("Take out") { store.removeItem(item.id) }
                            .buttonStyle(.borderless)
                    }
                }
            }
        }
        .padding(8)
        .padding(.leading, CGFloat(depth) * 16)
        .background(
            RoundedRectangle(cornerRadius: 8)
                .fill(targeted ? Color.accentColor.opacity(0.18) : (selected ? Color.accentColor.opacity(0.08) : Color(nsColor: .windowBackgroundColor)))
        )
        .overlay(
            RoundedRectangle(cornerRadius: 8)
                .stroke(targeted ? Color.accentColor : Color.clear, lineWidth: 2)
        )
        .overlay(
            FolderDropOverlay(
                onDrop: { paths in
                    store.receive(paths: paths, folder: path)
                },
                onHover: { hovering in
                    targeted = hovering
                }
            )
        )
    }
}

struct HelpManual: View {
    @Environment(\.dismiss) private var dismiss

    var body: some View {
        VStack(spacing: 0) {
            HStack(alignment: .center) {
                VStack(alignment: .leading, spacing: 2) {
                    Text("How to use Symfolio")
                        .font(.title2)
                    Text("The list, the shortcut folder, and the real copies are three different things.")
                        .foregroundStyle(.secondary)
                }
                Spacer()
                Button("Done") { dismiss() }
                    .keyboardShortcut(.cancelAction)
            }
            .padding(.horizontal, 24)
            .padding(.vertical, 16)
            Divider()
            ScrollView {
                VStack(alignment: .leading, spacing: 26) {
                    ForEach(HelpText.sections) { section in
                        VStack(alignment: .leading, spacing: 8) {
                            Text(section.title)
                                .font(.title3)
                            ForEach(Array(section.blocks.enumerated()), id: \.offset) { _, block in
                                switch block {
                                case .paragraph(let text):
                                    Text(text)
                                        .fixedSize(horizontal: false, vertical: true)
                                case .bullets(let items):
                                    VStack(alignment: .leading, spacing: 5) {
                                        ForEach(items, id: \.self) { item in
                                            HStack(alignment: .firstTextBaseline, spacing: 8) {
                                                Text("•")
                                                Text(item)
                                                    .fixedSize(horizontal: false, vertical: true)
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                .padding(24)
                .frame(maxWidth: 680, alignment: .leading)
                .textSelection(.enabled)
            }
        }
        .frame(width: 740, height: 700)
        .background(Color(nsColor: .windowBackgroundColor))
    }
}

private enum HelpBlock {
    case paragraph(String)
    case bullets([String])
}

private struct HelpSection: Identifiable {
    var title: String
    var blocks: [HelpBlock]
    var id: String { title }
}

private enum HelpText {
    static let sections: [HelpSection] = [
        HelpSection(title: "What this is for", blocks: [
            .paragraph("Symfolio keeps a list of the pictures and videos you want a colleague to see. You build that list while you are still choosing and editing. The original files stay where they are."),
            .paragraph("When the list is ready, you can do either or both of these: make a temporary folder of shortcuts and upload the real files to Dropbox, or write a full copy of the files into a folder on this Mac. The list itself is saved on this Mac. Closing the app, or deleting the shortcut folder, leaves the list in place."),
        ]),
        HelpSection(title: "A usual session", blocks: [
            .bullets([
                "On the right, type a name and click New folder.",
                "On the left, find the pictures and drag the ones you want onto that folder.",
                "Edit as you go. Saving over the same file keeps it on the list. Save As makes a new file, so add that new file if you want it shared.",
                "Type a name and click New shortcut folder when you want another list, with its own shortcuts.",
                "Click Make Dropbox folder when you want a folder of shortcuts.",
                "Open Upload with rclone, sign in to Dropbox once, try Dry run, then click Upload.",
                "Or click Copy full files if you want real files in a folder on this Mac.",
                "When you are finished with the shortcuts, click Delete Dropbox folder. The list remains, so you can make the folder again later.",
            ]),
        ]),
        HelpSection(title: "The window", blocks: [
            .paragraph("The left side browses the pictures on this Mac. The right side is the share list. The bar along the bottom makes the shortcut folder, copies real files, and uploads."),
            .paragraph("The line at the very top counts how many files are on the list and how large those originals are."),
        ]),
        HelpSection(title: "Finding pictures", blocks: [
            .paragraph("Go to folder is a set of shortcuts. Caustics, Pictures, and Animations are there to start. Click one to jump to that folder. To add another, click that folder once in the file list so it is highlighted, then click Add folder. If no folder is highlighted, Add folder opens a window and you choose the folder there. Right-click a shortcut and choose Delete shortcut to remove the button. The folder on disk stays put. When there are many shortcuts, more lines appear. The path under the buttons shows where you are. Click an earlier name in the path to go there. The left arrow goes up one folder. Command-Up does the same thing."),
            .paragraph("A folder shows every file in it. Double-click a folder to open it. Double-click a file to open it in the app that usually opens that file. Right-click for Open, Reveal in Finder, or Add to a share folder."),
            .paragraph("Search matches file names in the folder you are looking at. The grid and list buttons switch between large previews and rows. The arrow button next to them sorts by newest or by name. The circular arrow reloads the folder and its previews. Command-R does that too. Reload after you edit a file, so the preview matches what you saved."),
            .paragraph("Previews fill in by themselves. You can scroll without clicking the window first. The pictures on screen are prepared first."),
        ]),
        HelpSection(title: "Adding pictures to the list", blocks: [
            .paragraph("Click a share folder on the right so it is the destination. Then drag files onto it, or select files on the left and press Return. The Add button does the same thing. A PowerPoint file, a PDF, or any other ordinary file can go on the list with the pictures and videos."),
            .paragraph("Click selects one picture. Command-click adds or removes a picture from the selection. Shift-click selects the range between the last picture you clicked and this one."),
            .paragraph("Each picture is on the list once. Drag it onto another share folder and the list moves it there. A small label on the picture shows the share folder it is in."),
            .paragraph("You can drag a whole folder onto a share folder. The app asks before adding the files that sit directly in that folder. Files in folders inside it are left out. If the folder holds more than 400 files, open it and choose the ones you want."),
            .paragraph("Take out removes one picture from the list. Take all out removes every picture listed directly in that share folder, and leaves folders inside it alone. Remove takes that share folder off the list, including folders inside it. In each case the files stay where they are on this Mac."),
        ]),
        HelpSection(title: "Share folders", blocks: [
            .paragraph("New folder makes a folder at the top of the current list. To nest one, click the folder that should contain it, type a name, and click Subfolder. Names are plain words, without slashes. The line above the list names the shortcut folder these belong to."),
            .paragraph("These folders exist in the list first. They become real folders inside the shortcut folder only when you click Make Dropbox folder or Update Dropbox folder."),
        ]),
        HelpSection(title: "Editing a picture that is already on the list", blocks: [
            .paragraph("The list remembers the file’s location. Save your changes over that same file and the list, the shortcut, and a later upload all use the saved version."),
            .paragraph("Save As writes a different file. The list still points at the older one until you add the new file. After an edit, click the circular arrow so the preview catches up."),
        ]),
        HelpSection(title: "The shortcut folder", blocks: [
            .paragraph("The menu at the bottom lists every shortcut folder. Each one has its own pictures. Switching the menu switches the list. New shortcut folder starts an empty list and keeps the others as they are. Its shortcuts are written into a folder under Symfolio shares in your home folder. Remove from list takes that name out of the menu and leaves the folder on disk."),
            .paragraph("Make Dropbox folder writes shortcuts for the list you are editing. A shortcut is a stand-in that points at the original picture. The original stays in Pictures or in Animations. Symfolio writes those shortcuts into the folder shown at the bottom of the window. Choose folder picks a different place. Update changes only that one shortcut folder."),
            .paragraph("The status line tells you whether that folder matches the list. After you add, move, or take out pictures, click Update Dropbox folder so the shortcuts catch up. Show in Finder opens the folder."),
            .paragraph("The Dropbox app on this Mac does not turn those shortcuts into the real pictures. The shortcuts are there so Upload can follow them and send the real files. If you want a folder of real files on this Mac, use Copy full files."),
        ]),
        HelpSection(title: "Copy full files", blocks: [
            .paragraph("Copy full files asks you for a folder, then writes real pictures and videos into it, using the same share folders. Choose a new folder, or an existing folder that is outside your pictures and outside the shortcut folder. A sensible name is Symfolio-files in your home folder. When the copy finishes, Finder shows it."),
            .paragraph("The originals are left where they are. The shortcut folder is left as shortcuts. Copying again into the same place skips a file that is already the same."),
        ]),
        HelpSection(title: "Shrink photos over 5 MB", blocks: [
            .paragraph("This switch applies only when you click Copy full files. It is on unless you turn it off."),
            .paragraph("A photo larger than 5 MB, whose longer side is more than 2040 pixels, is saved as a JPEG with that longer side at 2040 pixels. A photo that is already 2040 pixels or smaller is copied unchanged, even if the file is over 5 MB. Videos are copied unchanged."),
            .paragraph("The reduced file is written only inside the copy folder. The original is not resized. A PowerPoint file or any other file that is not a photo is copied unchanged."),
        ]),
        HelpSection(title: "Convert RAW to JPEG", blocks: [
            .paragraph("This switch is off unless you turn it on. It also applies only to Copy full files."),
            .paragraph("While it is off, a RAW file is copied as a RAW file, and the summary says so. Turn it on and each RAW file is saved as a JPEG whose longer side is at most 2040 pixels. The RAW file is left out of that copy. The original RAW file stays where it is."),
            .paragraph("If a picture cannot be reduced, the app copies the original file and continues with the rest."),
        ]),
        HelpSection(title: "Deleting the shortcut folder", blocks: [
            .paragraph("Delete Dropbox folder removes the shortcuts in that folder. The share list stays on this Mac, so you can make the folder again whenever you want."),
            .paragraph("The app refuses the deletion if it finds a real file in that folder, or if the folder itself is a shortcut into your pictures. In that case it removes nothing. Pictures and videos already on Dropbox stay on Dropbox."),
        ]),
        HelpSection(title: "Uploading to Dropbox", blocks: [
            .paragraph("Open Upload with rclone. The first line says whether the upload tool is ready and whether Dropbox is signed in."),
            .paragraph("Sign in to Dropbox opens a page in your browser. Approve access there. Signing in does not send any files. You only need to do it once, or again if Dropbox asks you to reconnect."),
            .paragraph("The remote is the Dropbox folder that receives the files. The Remote field shows the one this list uses. A value such as dropbox:Symfolio means a folder named Symfolio in the account you signed in with."),
            .paragraph("Update the shortcut folder so it matches the list, then click Dry run. Dry run prints what would be sent and sends nothing. Upload then copies the real files by following the shortcuts, including a PowerPoint file or anything else on the list. The files on this Mac stay where they are. Upload does not use the shrink or RAW switches, so Dropbox receives the original files."),
            .paragraph("Upload adds files and replaces a file when the original has changed. It leaves alone anything already on Dropbox that you later take off the list. To remove one of those from Dropbox, delete it on the Dropbox website or in the Dropbox app."),
            .paragraph("If your colleague adds your shared folder to their Dropbox, the files count against their space as well as yours. A link that only lets them view or download does not fill their Dropbox in that way."),
        ]),
    ]
}

@main
struct SymfolioApp: App {
    init() {
        if CommandLine.arguments.contains("--self-test") {
            let code = ShareSelfTest.run()
            exit(code)
        }
    }

    var body: some Scene {
        WindowGroup("Symfolio") {
            ContentView()
        }
        .defaultSize(width: 1180, height: 760)
    }
}
