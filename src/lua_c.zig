// Shared Lua 5.4 C API bindings translated via translate-c in build.zig.
// Both lua.zig and lua_builtins.zig import this file so they share the same
// opaque type for lua_State.
pub const c = @import("lua_c");
