import Foundation
import Vision

// Input PNGs have already been normalized to their displayed EXIF orientation.
let arguments = Array(CommandLine.arguments.dropFirst())
guard arguments.count == 2 else { exit(2) }
let url = URL(fileURLWithPath: arguments[0])
let request = VNRecognizeTextRequest()
request.recognitionLevel = .accurate
request.recognitionLanguages = arguments[1].components(separatedBy: ",")
request.usesLanguageCorrection = true
request.minimumTextHeight = 0.003
try VNImageRequestHandler(url: url).perform([request])
let lines: [[String: Any]] = (request.results ?? []).compactMap { item in
    guard let text = item.topCandidates(1).first?.string else { return nil }
    let box = item.boundingBox
    return ["text": text, "box": [box.minX, 1 - box.maxY, box.width, box.height]]
}
FileHandle.standardOutput.write(try JSONSerialization.data(withJSONObject: lines))
