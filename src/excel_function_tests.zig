const std = @import("std");
const xl_imports = @import("xl_imports.zig");
const xl = xl_imports.xl;
const XLValue = @import("xlvalue.zig").XLValue;
const xl_helpers = @import("xl_helpers.zig");
const excel_function = @import("excel_function.zig");
const ExcelFunction = excel_function.ExcelFunction;

const allocator = std.heap.c_allocator;

fn baseType(xltype: anytype) @TypeOf(xltype) {
    return xltype & 0xFFF;
}

test "9-parameter ExcelFunction via C wrapper" {
    const TestFunc = ExcelFunction(.{
        .name = "TestSum9",
        .func = struct {
            fn f(
                a1: f64,
                a2: f64,
                a3: f64,
                a4: f64,
                a5: f64,
                a6: f64,
                a7: f64,
                a8: f64,
                a9: f64,
            ) !f64 {
                return a1 + a2 + a3 + a4 + a5 + a6 + a7 + a8 + a9;
            }
        }.f,
    });

    try std.testing.expectEqual(@as(usize, 9), TestFunc.excel_param_count);
    try std.testing.expectEqualStrings("QQQQQQQQQQ$", TestFunc.excel_type_string);

    var ops: [9]xl.XLOPER12 = undefined;
    for (&ops, 0..) |*op, i| {
        op.* = .{ .xltype = xl.xltypeNum, .val = .{ .num = @floatFromInt(i + 1) } };
    }

    const res = TestFunc.impl(
        &ops[0],
        &ops[1],
        &ops[2],
        &ops[3],
        &ops[4],
        &ops[5],
        &ops[6],
        &ops[7],
        &ops[8],
    );
    defer xl_helpers.destroyDllOwnedXloper(allocator, res);

    try std.testing.expectEqual(@as(@TypeOf(res.xltype), xl.xltypeNum), baseType(res.xltype));
    try std.testing.expectEqual(@as(f64, 45.0), res.val.num);
}

test "12-parameter ExcelFunction with mixed types and extraction failure cleanup" {
    const TestFunc = ExcelFunction(.{
        .name = "TestMixed12",
        .func = struct {
            fn f(
                s1: []const u8,
                s2: []const u8,
                n3: f64,
                n4: f64,
                n5: f64,
                n6: f64,
                n7: f64,
                n8: f64,
                n9: f64,
                opt10: ?f64,
                flag11: bool,
                n12: f64,
            ) !f64 {
                const extra: f64 = if (flag11) 100.0 else 0.0;
                return @as(f64, @floatFromInt(s1.len + s2.len)) +
                    n3 + n4 + n5 + n6 + n7 + n8 + n9 +
                    (opt10 orelse 0.0) + extra + n12;
            }
        }.f,
    });

    var str1 = try XLValue.fromUtf8String(allocator, "hello");
    defer str1.deinit();
    var str2 = try XLValue.fromUtf8String(allocator, "world");
    defer str2.deinit();

    var nums: [8]xl.XLOPER12 = undefined;
    for (&nums, 0..) |*op, i| {
        op.* = .{ .xltype = xl.xltypeNum, .val = .{ .num = @floatFromInt(i + 1) } };
    }
    var missing: xl.XLOPER12 = .{ .xltype = xl.xltypeMissing, .val = undefined };
    var flag: xl.XLOPER12 = .{ .xltype = xl.xltypeBool, .val = .{ .xbool = 1 } };

    // Success case: 5 + 5 + (1+2+3+4+5+6+7) + 0 + 100 + 8 = 146
    const res = TestFunc.impl(
        &str1.m_val,
        &str2.m_val,
        &nums[0],
        &nums[1],
        &nums[2],
        &nums[3],
        &nums[4],
        &nums[5],
        &nums[6],
        &missing,
        &flag,
        &nums[7],
    );
    defer xl_helpers.destroyDllOwnedXloper(allocator, res);
    try std.testing.expectEqual(@as(@TypeOf(res.xltype), xl.xltypeNum), baseType(res.xltype));
    try std.testing.expectEqual(@as(f64, 146.0), res.val.num);

    // Error case: pass wrong type for param 12 after extracting heap-allocated strings s1 and s2
    const err_res = TestFunc.impl(
        &str1.m_val,
        &str2.m_val,
        &nums[0],
        &nums[1],
        &nums[2],
        &nums[3],
        &nums[4],
        &nums[5],
        &nums[6],
        &missing,
        &flag,
        &missing, // non-optional f64 given xltypeMissing
    );
    defer xl_helpers.destroyDllOwnedXloper(allocator, err_res);
    try std.testing.expectEqual(@as(@TypeOf(err_res.xltype), xl.xltypeErr), baseType(err_res.xltype));
    try std.testing.expectEqual(@as(@TypeOf(err_res.val.err), xl.xlerrValue), err_res.val.err);
}

test "32-parameter ExcelFunction (max_params) via C wrapper" {
    const TestFunc = ExcelFunction(.{
        .name = "TestSum32",
        .func = struct {
            fn f(
                a1: f64,
                a2: f64,
                a3: f64,
                a4: f64,
                a5: f64,
                a6: f64,
                a7: f64,
                a8: f64,
                a9: f64,
                a10: f64,
                a11: f64,
                a12: f64,
                a13: f64,
                a14: f64,
                a15: f64,
                a16: f64,
                a17: f64,
                a18: f64,
                a19: f64,
                a20: f64,
                a21: f64,
                a22: f64,
                a23: f64,
                a24: f64,
                a25: f64,
                a26: f64,
                a27: f64,
                a28: f64,
                a29: f64,
                a30: f64,
                a31: f64,
                a32: f64,
            ) !f64 {
                return a1 + a2 + a3 + a4 + a5 + a6 + a7 + a8 +
                    a9 + a10 + a11 + a12 + a13 + a14 + a15 + a16 +
                    a17 + a18 + a19 + a20 + a21 + a22 + a23 + a24 +
                    a25 + a26 + a27 + a28 + a29 + a30 + a31 + a32;
            }
        }.f,
    });

    try std.testing.expectEqual(@as(usize, 32), TestFunc.excel_param_count);
    try std.testing.expectEqual(@as(usize, excel_function.max_params), TestFunc.excel_param_count);

    var ops: [32]xl.XLOPER12 = undefined;
    for (&ops, 0..) |*op, i| {
        op.* = .{ .xltype = xl.xltypeNum, .val = .{ .num = @floatFromInt(i + 1) } };
    }

    const res = TestFunc.impl(
        &ops[0],
        &ops[1],
        &ops[2],
        &ops[3],
        &ops[4],
        &ops[5],
        &ops[6],
        &ops[7],
        &ops[8],
        &ops[9],
        &ops[10],
        &ops[11],
        &ops[12],
        &ops[13],
        &ops[14],
        &ops[15],
        &ops[16],
        &ops[17],
        &ops[18],
        &ops[19],
        &ops[20],
        &ops[21],
        &ops[22],
        &ops[23],
        &ops[24],
        &ops[25],
        &ops[26],
        &ops[27],
        &ops[28],
        &ops[29],
        &ops[30],
        &ops[31],
    );
    defer xl_helpers.destroyDllOwnedXloper(allocator, res);

    // sum(1..32) = 32 * 33 / 2 = 528
    try std.testing.expectEqual(@as(@TypeOf(res.xltype), xl.xltypeNum), baseType(res.xltype));
    try std.testing.expectEqual(@as(f64, 528.0), res.val.num);
}
