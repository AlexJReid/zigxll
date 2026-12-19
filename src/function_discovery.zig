const std = @import("std");

/// Discovers all Excel functions in a given module at comptime
pub fn getAllFunctions(comptime module: type) []const type {
    return discoverDecls(module, "is_excel_function");
}

/// Discovers all Excel macros (commands) in a given module at comptime
pub fn getAllMacros(comptime module: type) []const type {
    return discoverDecls(module, "is_excel_macro");
}

fn discoverDecls(comptime module: type, comptime marker: []const u8) []const type {
    if (@typeInfo(module) != .@"struct") {
        @compileError("Expected struct type");
    }
    const decls = std.meta.declarations(module);
    comptime var results: []const type = &.{};

    inline for (decls) |decl_name| {
        const field = @field(module, decl_name);
        const T = @TypeOf(field);
        if (@typeInfo(T) == .type) {
            const ActualType = field;
            if (@typeInfo(ActualType) == .@"struct") {
                if (@hasDecl(ActualType, marker)) {
                    results = results ++ [_]type{ActualType};
                }
            }
        }
    }

    return results;
}
