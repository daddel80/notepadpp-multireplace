#!/usr/bin/env bash
# This file is part of the MultiReplace plugin for Notepad++.
# Copyright (C) 2026 Thomas Knoefel
#
# This program is free software: you can redistribute it and/or modify
# it under the terms of the GNU General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.
#
# This program is distributed in the hope that it will be useful,
# but WITHOUT ANY WARRANTY; without even the implied warranty of
# MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
# GNU General Public License for more details.
#
# You should have received a copy of the GNU General Public License
# along with this program. If not, see <https://www.gnu.org/licenses/>.
#
# GPL section 7 terms for all MultiReplace files under this copyright:
# modified versions, including ports and rewrites by hand or with AI, must
# keep this notice, credit "MultiReplace by Thomas Knoefel" in their
# Appropriate Legal Notices and not be passed off as the original. Please
# name MultiReplace for ideas too.

# Builds and runs the QA for [Lua] SafeMode (lua_safe_mode_qa.cpp) with the bundled Lua under AddressSanitizer
# and UndefinedBehaviorSanitizer.
#
# Needs bash, gcc and g++ with C++17.
# Usage: lua_safe_mode_qa.sh [work dir]
#   work dir  objects and program; default ${TMPDIR:-/tmp}/lua_safe_mode_qa
set -euo pipefail

here="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
src="$here/.."
work="${1:-${TMPDIR:-/tmp}/lua_safe_mode_qa}"
mkdir -p "$work"

# The interpreter and the compiler front end bring a main of their own
for file in "$src"/lua/*.c; do
    name="$(basename "$file" .c)"
    [[ "$name" == lua || "$name" == luac ]] && continue
    gcc -O1 -g -fsanitize=address,undefined -DLUA_USE_POSIX -I"$src/lua" -c "$file" -o "$work/$name.o"
done

g++ -std=c++17 -O1 -g -Wall -Wextra -fsanitize=address,undefined -I"$src/lua" \
    "$here/lua_safe_mode_qa.cpp" "$work"/*.o -o "$work/lua_safe_mode_qa"
"$work/lua_safe_mode_qa"
