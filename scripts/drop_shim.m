// Drop helper for Blood Sheet (stage 11).
//
// Blood's mac shell (0.0.26) has no file-drop or open-document event: its FileDrop host
// capability is still reserved. This small library is loaded into our own app by the launcher
// (DYLD_INSERT_LIBRARIES, see scripts/launcher.applescript). It
//   1. makes the app's window accept dropped files (Finder drags onto the window), and
//   2. takes "open documents" Apple events sent to the running app (files dropped on its Dock
//      icon, or opened from Finder while it runs),
// and writes the paths, one a line, to
//   ~/Library/Application Support/blood-sheet/drops/<pid>
// which the app looks at a few times a second (`drop_poll`) and then removes.
//
// It changes nothing else: no drawing, no keys, no other events. With BLOOD_SHEET_SHIM_LOG=1
// it logs what it does to stderr.
//
// Build: clang -dynamiclib -fobjc-arc -framework Cocoa -o libbloodsheet-drop.dylib drop_shim.m

#import <Cocoa/Cocoa.h>
#import <objc/runtime.h>
#include <stdlib.h>
#include <string.h>
#include <unistd.h>

static BOOL gLog = NO;
static BOOL gEventsInstalled = NO;

static void shim_log(NSString *text) {
    if (gLog) fprintf(stderr, "blood-sheet-drop: %s\n", text.UTF8String);
}

static NSString *drop_file(void) {
    NSString *dir = [NSString stringWithUTF8String:getenv("BLOOD_SHEET_APPDIR") ?: ""];
    if (dir.length == 0) {
        dir = [NSHomeDirectory() stringByAppendingPathComponent:@"Library/Application Support/blood-sheet"];
    }
    return [dir stringByAppendingPathComponent:[NSString stringWithFormat:@"drops/%d", getpid()]];
}

// Adds paths to the hand-over file (written whole and renamed, so the app never reads half).
static void hand_over(NSArray<NSString *> *paths) {
    if (paths.count == 0) return;
    NSString *file = drop_file();
    [[NSFileManager defaultManager] createDirectoryAtPath:file.stringByDeletingLastPathComponent
                              withIntermediateDirectories:YES attributes:nil error:nil];
    NSMutableString *text = [NSMutableString stringWithString:
        ([NSString stringWithContentsOfFile:file encoding:NSUTF8StringEncoding error:nil] ?: @"")];
    for (NSString *p in paths) {
        if ([p rangeOfString:@"\n"].location != NSNotFound) continue;
        [text appendFormat:@"%@\n", p];
    }
    NSError *err = nil;
    if (![text writeToFile:file atomically:YES encoding:NSUTF8StringEncoding error:&err]) {
        shim_log([NSString stringWithFormat:@"cannot write %@: %@", file, err]);
        return;
    }
    shim_log([NSString stringWithFormat:@"handed over %lu path(s)", (unsigned long)paths.count]);
}

static NSArray<NSString *> *file_paths(id<NSDraggingInfo> info) {
    NSArray *urls = [[info draggingPasteboard] readObjectsForClasses:@[ [NSURL class] ]
                                                             options:@{ NSPasteboardURLReadingFileURLsOnlyKey : @YES }];
    NSMutableArray *out = [NSMutableArray array];
    for (NSURL *u in urls) {
        if (u.isFileURL && u.path.length > 0) [out addObject:u.path];
    }
    return out;
}

// The dragging methods NSWindow gets in this process (NSWindow's own ones only pass the
// messages on to the window's delegate, which in a Blood app does not take drops).
static NSDragOperation shim_entered(id self, SEL _cmd, id<NSDraggingInfo> info) {
    return file_paths(info).count > 0 ? NSDragOperationCopy : NSDragOperationNone;
}

static BOOL shim_prepare(id self, SEL _cmd, id<NSDraggingInfo> info) {
    return file_paths(info).count > 0;
}

static BOOL shim_perform(id self, SEL _cmd, id<NSDraggingInfo> info) {
    NSArray *paths = file_paths(info);
    hand_over(paths);
    return paths.count > 0;
}

static void accept_drops(NSWindow *w) {
    static BOOL methods = NO;
    if (!methods) {
        methods = YES;
        Class c = [NSWindow class];
        class_replaceMethod(c, @selector(draggingEntered:), (IMP)shim_entered, "Q@:@");
        class_replaceMethod(c, @selector(draggingUpdated:), (IMP)shim_entered, "Q@:@");
        class_replaceMethod(c, @selector(prepareForDragOperation:), (IMP)shim_prepare, "c@:@");
        class_replaceMethod(c, @selector(performDragOperation:), (IMP)shim_perform, "c@:@");
    }
    if (w == nil || objc_getAssociatedObject(w, &gLog) != nil) return;
    objc_setAssociatedObject(w, &gLog, @YES, OBJC_ASSOCIATION_RETAIN_NONATOMIC);
    [w registerForDraggedTypes:@[ NSPasteboardTypeFileURL ]];
    shim_log([NSString stringWithFormat:@"window %p (%s) accepts file drops", w, object_getClassName(w)]);
}

@interface BloodSheetOpener : NSObject
@end

@implementation BloodSheetOpener
- (void)openDocuments:(NSAppleEventDescriptor *)event withReply:(NSAppleEventDescriptor *)reply {
    NSAppleEventDescriptor *list = [event paramDescriptorForKeyword:keyDirectObject];
    NSMutableArray *paths = [NSMutableArray array];
    NSInteger n = list.numberOfItems;
    for (NSInteger i = (n == 0 ? 0 : 1); i <= n; i++) {
        NSAppleEventDescriptor *d = (n == 0) ? list : [list descriptorAtIndex:i];
        NSURL *u = d.fileURLValue;
        if (u.isFileURL) [paths addObject:u.path];
    }
    shim_log([NSString stringWithFormat:@"open documents event with %lu file(s)", (unsigned long)paths.count]);
    hand_over(paths);
}
@end

static BloodSheetOpener *gOpener;

static void set_up(NSWindow *w) {
    accept_drops(w);
    if (!gEventsInstalled) {
        // After the app finished launching, so the app's own handler does not replace ours.
        gEventsInstalled = YES;
        gOpener = [BloodSheetOpener new];
        [[NSAppleEventManager sharedAppleEventManager] setEventHandler:gOpener
                                                           andSelector:@selector(openDocuments:withReply:)
                                                         forEventClass:kCoreEventClass
                                                            andEventID:kAEOpenDocuments];
        shim_log(@"open-documents handler installed");
    }
}

__attribute__((constructor)) static void blood_sheet_drop_init(void) {
    gLog = getenv("BLOOD_SHEET_SHIM_LOG") != NULL && strcmp(getenv("BLOOD_SHEET_SHIM_LOG"), "1") == 0;
    shim_log(@"loaded");
    NSNotificationCenter *nc = [NSNotificationCenter defaultCenter];
    for (NSNotificationName name in @[ NSWindowDidBecomeKeyNotification, NSWindowDidBecomeMainNotification, NSWindowDidUpdateNotification ]) {
        [nc addObserverForName:name object:nil queue:nil usingBlock:^(NSNotification *note) {
            if ([note.object isKindOfClass:[NSWindow class]]) set_up(note.object);
        }];
    }
}
