import AppKit
import Foundation

// Accept only a random job ID. A workbook path or script can never be supplied by a client.
let manager = FileManager.default
let args = CommandLine.arguments
guard args.count == 2, args[1].range(of: "^[0-9a-f]{32}$", options: .regularExpression) != nil else {exit(2)}
let base = Bundle.main.bundleURL.deletingLastPathComponent().resolvingSymlinksInPath()
let job = base.appendingPathComponent(".jobs").appendingPathComponent(args[1])
guard job.resolvingSymlinksInPath().path == job.path else {exit(3)}
let request = job.appendingPathComponent("actions.json")
let workbook = job.appendingPathComponent("edited.numbers")
for file in [request,workbook] {
    guard file.resolvingSymlinksInPath().path == file.path,
          let attr = try? manager.attributesOfItem(atPath:file.path),
          attr[.type] as? FileAttributeType == .typeRegular,
          (attr[.ownerAccountID] as? NSNumber)?.uint32Value == getuid(),
          (attr[.referenceCount] as? NSNumber)?.intValue == 1 else {exit(4)}
}
let result = job.appendingPathComponent("result.txt")
func end(_ message: String) -> Never {
    do {try message.write(to: result, atomically:true, encoding:.utf8)}
    catch {exit(5)}
    exit(0)
}
guard let data = try? Data(contentsOf:request), data.count <= 1_000_000,
      let action = try? JSONDecoder().decode([String].self,from:data),
      let kind=action.first,
      ["pdf","xlsx","formulas","values","sort","freeze","transpose","unmerge","delete_table","delete_sheet"].contains(kind)
      else {end("Invalid job.")}
for ext in ["xlsx","pdf"] where manager.fileExists(atPath: job.appendingPathComponent("export."+ext).path) {
    end("Export name already in use.")
}
var failure:NSDictionary?
guard let url=Bundle.main.url(forResource:"Actions",withExtension:"scpt"),
    let script=NSAppleScript(contentsOf:url,error:&failure) else {end("Unable to load Numbers Actions.")}
let event = NSAppleEventDescriptor(eventClass: 0x61736372, eventID: 0x70736272,
                                 targetDescriptor:nil,returnID:-1,transactionID:0)
event.setParam(NSAppleEventDescriptor(string:"processjob"),forKeyword:0x736e616d)
let params = NSAppleEventDescriptor.list()
params.insert(NSAppleEventDescriptor(string:job.path),at:1)
let payload = NSAppleEventDescriptor.list()
for (i,value) in action.enumerated() {payload.insert(NSAppleEventDescriptor(string:value),at:i+1)}
params.insert(payload,at:2)
event.setParam(params,forKeyword:0x2d2d2d2d)
let response=script.executeAppleEvent(event,error:&failure)
end(response.stringValue ?? "Numbers did not return a result. Check Automation permission.")
