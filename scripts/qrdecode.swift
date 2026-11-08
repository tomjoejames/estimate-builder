import Foundation
import CoreImage
import Vision

// Decodes QR codes in the given PNG files and prints "file<TAB>payload".
for path in CommandLine.arguments.dropFirst() {
    guard let url = URL(string: "file://" + path),
          let ci = CIImage(contentsOf: url) else {
        print("\(path)\t<<unreadable>>"); continue
    }
    let request = VNDetectBarcodesRequest()
    request.symbologies = [.qr]
    let handler = VNImageRequestHandler(ciImage: ci, options: [:])
    do {
        try handler.perform([request])
        let results = (request.results ?? []).compactMap { $0.payloadStringValue }
        print("\(path)\t\(results.first ?? "<<no code found>>")")
    } catch {
        print("\(path)\t<<error: \(error)>>")
    }
}
