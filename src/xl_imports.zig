// Shared Excel C bindings translated via translate-c in build.zig.
// win_compat.h provides minimal Windows types on all platforms,
// avoiding full windows.h which fails on native MSVC.
pub const xl = @import("xl_c");
