import Foundation
import Vision
import CoreGraphics
import ImageIO

struct OCRItem: Codable {
    let image: String
    let text: String
    let confidence: Float
    let x: Double
    let y: Double
    let width: Double
    let height: Double
}

func fail(_ message: String) -> Never {
    fputs(message + "\n", stderr)
    exit(1)
}

guard CommandLine.arguments.count >= 2 else {
    fail("Usage: swift_vision_ocr <image-path> [image-path ...]")
}

let recognitionLevel = VNRequestTextRecognitionLevel.accurate
let languages = ["zh-Hans", "en-US"]
let encoder = JSONEncoder()
encoder.outputFormatting = [.withoutEscapingSlashes]

for imagePath in CommandLine.arguments.dropFirst() {
    let url = URL(fileURLWithPath: imagePath)
    guard let source = CGImageSourceCreateWithURL(url as CFURL, nil),
          let image = CGImageSourceCreateImageAtIndex(source, 0, nil) else {
        fputs("Cannot read image: \(imagePath)\n", stderr)
        continue
    }

    let request = VNRecognizeTextRequest { request, error in
        if let error = error {
            fputs("OCR failed for \(imagePath): \(error.localizedDescription)\n", stderr)
            return
        }

        guard let observations = request.results as? [VNRecognizedTextObservation] else {
            return
        }

        for observation in observations {
            guard let candidate = observation.topCandidates(1).first else {
                continue
            }
            let box = observation.boundingBox
            let item = OCRItem(
                image: (imagePath as NSString).lastPathComponent,
                text: candidate.string,
                confidence: candidate.confidence,
                x: box.origin.x,
                y: box.origin.y,
                width: box.size.width,
                height: box.size.height
            )
            if let data = try? encoder.encode(item),
               let line = String(data: data, encoding: .utf8) {
                print(line)
            }
        }
    }

    request.recognitionLevel = recognitionLevel
    request.usesLanguageCorrection = true
    request.recognitionLanguages = languages
    request.minimumTextHeight = 0.004

    let handler = VNImageRequestHandler(cgImage: image, options: [:])
    do {
        try handler.perform([request])
    } catch {
        fputs("OCR handler failed for \(imagePath): \(error.localizedDescription)\n", stderr)
    }
}
