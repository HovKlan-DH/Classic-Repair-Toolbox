import SwiftUI

// Not part of the app. This project exists so Xcode signs for the app's bundle id: building it
// for the iPhone makes the "Apple Development" certificate and the provisioning profile that
// the .NET build of CRT.Mobile.iOS then signs with. See CLAUDE.md, "On your own iPhone".
@main
struct CRTSigningApp: App {
    var body: some Scene {
        WindowGroup {
            Text("CRT signing helper - not the app")
        }
    }
}
