#import <Cocoa/Cocoa.h>

int main(void) {
    @autoreleasepool {
        NSString *folder = NSBundle.mainBundle.bundlePath.stringByDeletingLastPathComponent;
        NSString *script = [folder stringByAppendingPathComponent:@"interfaz.py"];
        NSArray *interpreters = @[
            [folder stringByAppendingPathComponent:@".venv/bin/python3"],
            @"/usr/local/bin/python3",
            @"/Library/Frameworks/Python.framework/Versions/Current/bin/python3",
            @"/opt/homebrew/bin/python3"
        ];
        NSFileManager *files = NSFileManager.defaultManager;
        if ([files isReadableFileAtPath:script]) {
            for (NSString *path in interpreters) {
                if (![files isExecutableFileAtPath:path]) continue;
                NSTask *task = [NSTask new];
                task.executableURL = [NSURL fileURLWithPath:path];
                task.arguments = @[@"-B", script];
                task.currentDirectoryURL = [NSURL fileURLWithPath:folder];
                if (![task launchAndReturnError:nil]) continue;
                [task waitUntilExit];
                if (task.terminationStatus == 0) return 0;
                break;
            }
        }
        [NSApplication sharedApplication];
        NSAlert *alert = [NSAlert new];
        alert.messageText = @"No se pudo abrir Buscar propiedades";
        alert.informativeText = @"Mantén la aplicación dentro de la carpeta scrapper y revisa la instalación en README.txt.";
        [alert runModal];
        return 1;
    }
}
