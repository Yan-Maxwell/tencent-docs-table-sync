import Foundation
import Security

// A separate executable gives the login keychain a stable access identity
// without authorizing every script run by the Python interpreter.
let arguments = CommandLine.arguments
guard arguments.count == 3 else { exit(2) }
let query: [String: Any] = [
    kSecClass as String: kSecClassGenericPassword,
    kSecAttrService as String: "local.tencent-docs-table-sync",
    kSecAttrAccount as String: arguments[2],
]

func finish(_ status: OSStatus) -> Never {
    if status == errSecSuccess {
        exit(0)
    }
    if status == errSecItemNotFound {
        exit(3)
    }
    FileHandle.standardError.write(Data(String(status).utf8))
    exit(1)
}

switch arguments[1] {
case "read":
    // The launcher reads the secret through a pipe.
    guard isatty(STDOUT_FILENO) == 0 else { exit(2) }
    var search = query
    search[kSecReturnData as String] = true
    search[kSecMatchLimit as String] = kSecMatchLimitOne
    var result: CFTypeRef?
    let status = SecItemCopyMatching(search as CFDictionary, &result)
    guard status == errSecSuccess else { finish(status) }
    guard let data = result as? Data else { exit(2) }
    FileHandle.standardOutput.write(data)
case "write":
    let data = FileHandle.standardInput.readDataToEndOfFile()
    guard !data.isEmpty else { exit(2) }
    let attributes = [kSecValueData as String: data]
    let status = SecItemUpdate(query as CFDictionary, attributes as CFDictionary)
    if status != errSecItemNotFound {
        finish(status)
    }
    var item = query
    item[kSecValueData as String] = data
    item[kSecAttrLabel as String] = "表格同步 · 腾讯文档 Token"
    finish(SecItemAdd(item as CFDictionary, nil))
default:
    exit(2)
}
