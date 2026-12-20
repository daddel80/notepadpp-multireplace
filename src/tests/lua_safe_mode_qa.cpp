// This file is part of the MultiReplace plugin for Notepad++.
// Copyright (C) 2026 Thomas Knoefel
//
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU General Public License as published by
// the Free Software Foundation, either version 3 of the License, or
// (at your option) any later version.
//
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
// GNU General Public License for more details.
//
// You should have received a copy of the GNU General Public License
// along with this program. If not, see <https://www.gnu.org/licenses/>.
//
// GPL section 7 terms for all MultiReplace files under this copyright:
// modified versions, including ports and rewrites by hand or with AI, must
// keep this notice, credit "MultiReplace by Thomas Knoefel" in their
// Appropriate Legal Notices and not be passed off as the original. Please
// name MultiReplace for ideas too.

// QA harness for [Lua] SafeMode: the script LuaEngine::applyLuaSafeMode runs, on the bundled Lua, with the
// helper script loaded after it as the engine does.
//   K. kept: the clock functions of os, the text and number libraries, the helpers
//   O. switched off: whatever reaches files, programs or the interpreter stops and names itself
//   G. the guards: nothing behind them, nothing left in them
//   D. default: without the script nothing is switched off
//
// Build and run: lua_safe_mode_qa.sh
#include "lua.hpp"
#include "../LuaEmbedded.h"

#include <cstdio>
#include <string>

static int failures = 0;

static bool runScript(lua_State* L, const char* script)
{
    const bool ok = luaL_loadstring(L, script) == LUA_OK && lua_pcall(L, 0, 0, 0) == LUA_OK;
    if (!ok) std::printf("script failed: %s\n", lua_tostring(L, -1));
    lua_settop(L, 0);
    return ok;
}

static lua_State* newState(bool safeMode)
{
    lua_State* L = luaL_newstate();
    luaL_openlibs(L);
    if (safeMode && !runScript(L, LUA_SAFE_MODE_CODE)) ++failures;
    if (!runScript(L, LUA_SOURCE_CODE)) ++failures;
    return L;
}

// The chunk's first result as text, or "error: " and the message
static std::string run(lua_State* L, const std::string& code)
{
    std::string result;
    if (luaL_loadbufferx(L, code.data(), code.size(), "formula", "t") != LUA_OK || lua_pcall(L, 0, 1, 0) != LUA_OK) {
        result = std::string("error: ") + lua_tostring(L, -1);
    }
    else if (lua_isnil(L, -1)) {
        result = "nil";
    }
    else {
        result = luaL_tolstring(L, -1, nullptr);
    }
    lua_settop(L, 0);
    return result;
}

static void report(const char* label, const std::string& code, const std::string& got, bool ok, const std::string& expected)
{
    std::printf("%s %s: %s -> %s", ok ? "PASS" : "FAIL", label, code.c_str(), got.c_str());
    if (!ok) { std::printf(" (expected %s)", expected.c_str()); ++failures; }
    std::printf("\n");
}

static void check(const char* label, lua_State* L, const std::string& code, const std::string& expected)
{
    const std::string got = run(L, code);
    report(label, code, got, got == expected, expected);
}

// The chunk stops at its own line with the message naming what is switched off
static void checkOff(const char* label, lua_State* L, const std::string& code, const std::string& name)
{
    const std::string expected = "error: [string \"formula\"]:1: '" + name + "' is switched off by [Lua] SafeMode in MultiReplace.ini";
    const std::string got = run(L, code);
    report(label, code, got, got == expected, expected);
}

int main()
{
    lua_State* L = newState(true);

    check("K1", L, "return type(os.date('%Y'))", "string");
    check("K2", L, "return type(os.time())", "number");
    check("K3", L, "return type(os.clock())", "number");
    check("K4", L, "return os.difftime(5, 3) == 2", "true");
    check("K5", L, "return os.date('!%Y-%m-%d %H:%M:%S', 1700000000)", "2023-11-14 22:13:20");
    check("K6", L, "return (pcall(os.date, '%Q'))", "false");
    check("K7", L, "return type(string.format) .. type(table.concat) .. type(math.floor) .. type(utf8.char)",
        "functionfunctionfunctionfunction");
    check("K8", L, "return type(set) .. type(cond) .. type(fmtN) .. type(lkp) .. type(lvars) .. type(lcmd)",
        "functionfunctionfunctionfunctionfunctionfunction");
    check("K9", L, "return cond(1 < 2, 'a', 'b').result", "a");

    checkOff("O1", L, "os.execute('x')", "os.execute");
    checkOff("O2", L, "os.exit()", "os.exit");
    checkOff("O3", L, "return os.getenv('PATH')", "os.getenv");
    checkOff("O4", L, "os.remove('x')", "os.remove");
    checkOff("O5", L, "os.rename('x', 'y')", "os.rename");
    checkOff("O6", L, "os.setlocale('C')", "os.setlocale");
    checkOff("O7", L, "return os.tmpname()", "os.tmpname");
    checkOff("O8", L, "io.open('x')", "io.open");
    checkOff("O9", L, "io.popen('x')", "io.popen");
    checkOff("O10", L, "for line in io.lines('x') do end", "io.lines");
    checkOff("O11", L, "io.write('x')", "io.write");
    checkOff("O12", L, "return io.stdout", "io.stdout");
    checkOff("O13", L, "package.loadlib('x', 'y')", "package.loadlib");
    checkOff("O14", L, "return package.path", "package.path");
    checkOff("O15", L, "return package.loaded", "package.loaded");
    checkOff("O16", L, "return debug.getregistry()", "debug.getregistry");
    checkOff("O17", L, "return debug.getupvalue(os.date, 1)", "debug.getupvalue");
    checkOff("O18", L, "dofile('x')", "dofile");
    checkOff("O19", L, "local f = load('return 1')", "load");
    checkOff("O20", L, "loadfile('x')", "loadfile");
    checkOff("O21", L, "require('os')", "require");
    checkOff("O22", L, "collectgarbage()", "collectgarbage");

    check("G1", L, "return getmetatable(os)", "false");
    check("G2", L, "return (pcall(setmetatable, os, {}))", "false");
    check("G3", L, "return (pcall(setmetatable, io, nil))", "false");
    check("G4", L, "return rawget(os, 'execute')", "nil");
    check("G5", L, "return next(io) == nil and next(package) == nil and next(debug) == nil", "true");
    check("G6", L, "local n = 0; for _ in pairs(os) do n = n + 1 end; return n", "4");
    check("G7", L, "return os.nothing", "nil");
    check("G8", L, "return rawget(_G, 'load') == load and rawget(_G, 'io') == io", "true");
    lua_close(L);

    L = newState(false);
    check("D1", L, "return type(os.execute) .. ' ' .. type(io.open) .. ' ' .. type(package.loadlib) .. ' ' .. type(debug.getregistry)",
        "function function function function");
    check("D2", L, "return type(load) .. ' ' .. type(require) .. ' ' .. type(dofile) .. ' ' .. type(collectgarbage)",
        "function function function function");
    lua_close(L);

    std::printf("\n%s (%d failure%s)\n", failures == 0 ? "ALL CHECKS PASSED" : "CHECKS FAILED", failures, failures == 1 ? "" : "s");
    return failures == 0 ? 0 : 1;
}
