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
//
// ExprTkEngine.h
// Concrete IFormulaEngine implementation backed by the ExprTk header-
// only mathematical expression library. The engine is intended for
// numeric work: arithmetic on capture groups, counter math, simple
// conditional logic with if/else.
//
// Surface visible to user scripts:
//
//   Variables (numeric, read-only):
//     CNT  LCNT  LINE  LPOS  APOS  COL  HIT
//     (CNT/LCNT/LINE/LPOS/APOS/COL mirror the FormulaVars counter set;
//      HIT is the full match parsed as a number, equivalent to num(0).)
//
//   Variables (string, read-only):
//     FPATH  FNAME
//
//   Functions:
//     num(N)  -> capture group N as double
//                * num(0) = the full match (same as HIT)
//                * num(1) = first capture group
//                * num(N) = N-th capture group
//                Text is read by parseNumber (NumberParse.h): '.' or
//                ',' as decimal separator, leading spaces and a sign.
//                A capture that does not parse as a number yields NaN;
//                NaN propagates through arithmetic and is surfaced as
//                an explicit error rather than silently coerced to 0.
//     txt(N)  -> capture group N as raw string
//     skip()  -> mark the current match to be left untouched
//     seq([start, [inc]])
//             -> sequence value start + (CNT-1)*inc.
//                Both arguments default to 1 so seq() yields 1,2,3,...
//                Useful for numbering matches without writing the
//                start+(CNT-1)*inc formula by hand.
//     numcol(N) / numcol('name')
//             -> CSV column on the current row, parsed as double.
//                Index is 1-based; "name" looks up the document's
//                first line as a header. NaN on missing column or
//                non-numeric content. Requires CSV mode to be active.
//     txtcol(N) / txtcol('name')
//             -> CSV column on the current row, as raw string. Same
//                addressing rules as numcol.
//     loadlib(p) -> load a library of user-defined functions from path p
//                (typically used in an empty-Find init slot)
//
// The match text is intentionally not exposed as a string variable.
// Use txt(0) for the raw match string, HIT or num(0) for the numeric
// form, or a Boost backref \0 in the literal part of the template.
//
// Lifecycle:
//   1. Construct via EngineFactory::create(EngineType::ExprTk, host).
//      The host shows errors and dialogs, escapes regex output and
//      reads CSV columns.
//   2. initialize() registers variables and functions in two symbol
//      tables: match-bound ones and the built-ins usable everywhere.
//   3. compile(template) splits the template into segments and pre-
//      compiles every (?=expr) block; compiled templates are kept per
//      script for the document.
//   4. execute(template, vars, ...) updates the per-match variables
//      and evaluates each compiled expression in document order.
//   5. shutdown() releases the compiled templates and the library.
//
// Threading:
//   Not thread-safe. Each tab owns its own engine instance.

#pragma once

#include "IFormulaEngine.h"
#include "IFormulaEngineHost.h"
#include "../exprtk/ExprTkPatternParser.h"
#include "../exprtk/EcmdParser.h"
#include "../exprtk/FormatSpec.h"
#include "../exprtk/MatchHistory.h"

// ExprTk is a single-header library that pulls in a fair amount of
// template machinery, so the include lives here in the engine TU
// only. Other code paths see ExprTkEngine through IFormulaEngine.
#include "../exprtk/third_party/exprtk.hpp"

#include <cstdint>
#include <memory>
#include <unordered_map>
#include <unordered_set>
#include <random>
#include <string>
#include <vector>

namespace MultiReplaceEngine {

    class ExprTkEngine final : public IFormulaEngine {
    public:
        explicit ExprTkEngine(IFormulaEngineHost* host);
        ~ExprTkEngine() override;

        // ----- IFormulaEngine -----------------------------------------------

        bool initialize() override;
        void shutdown()   override;

        // ecmd-loaded user libraries live for one document of a run.
        // beginDocument() discards the library state of the previous one,
        // so the .elib files are read fresh from disk and removing the
        // loadlib() init slot makes its functions disappear.
        // _errorSkipCount / _skipAllErrors are reset once per run by the base.
        void beginDocument() override;

        bool compile(const std::string& scriptUTF8, std::size_t ruleIndex = static_cast<std::size_t>(-1)) override;

        FormulaResult execute(
            const std::string& scriptUTF8,
            const FormulaVars& vars,
            ReplaceMode mode,
            int  documentCodepage
        ) override;

        EngineType   type()        const override { return EngineType::ExprTk; }
        std::wstring shortName()   const override { return L"ExprTk"; }
        std::wstring shortLetter() const override { return L"E"; }

    private:
        // Type aliases for ExprTk's templated machinery. Restricting the
        // engine to double precision keeps the symbol table simple and is
        // sufficient for the use cases we target.
        using symbol_table_t = exprtk::symbol_table<double>;
        using expression_t = exprtk::expression<double>;
        using parser_t = exprtk::parser<double>;

        // ----- internal helpers --------------------------------------------

        // Format and surface an error to the host, which shows a dialog or,
        // with error dialogs off, a status line (as for LuaEngine).
        // The body is prefixed with "ExprTk: " so the user can immediately
        // tell which engine raised the error in mixed-engine workspaces.
        void reportError(IFormulaEngineHost::ErrorCategory category,
            const std::string& details);

        // Invalid-result handling for both the numeric and return-list
        // paths. Triggered on NaN or Inf: bumps the skip counter and may
        // show the recoverable dialog. The original match stays intact
        // when the user skips, so no data is lost.
        void handleInvalid(const std::string& exprText);

        // Parse a UTF-8 capture string into a double. Returns NaN for
        // empty / non-numeric input. Accepts both '.' and ',' as decimal
        // separator.
        static double parseCaptureToDouble(const std::string& s);

        // Format a double for the replace output: FormatSpec::formatDefault,
        // empty for NaN and Inf.
        static std::string formatDouble(double value);

        // Append the elements of an ExprTk return-value list ('return
        // [...]') onto out, unescaped. Unknown element types are skipped
        // so a future ExprTk extension cannot break a running replace.
        // A NaN or Inf scalar element sets _outputHadInvalid so the
        // caller can skip the match like on the numeric path.
        void appendExprtkResults(const expression_t& expr, std::string& out);

        // Append formula output so the host's replace step keeps it
        // literal: regex specials or extended-mode backslashes are escaped.
        // Literal template text bypasses this and keeps its meaning.
        void appendOutput(std::string& out, const std::string& text, ReplaceMode mode);

        // ExprTk-callable wrapper: implements num(N). Reads from the
        // _captures vector populated at the start of execute().
        // Out-of-range indices return 0.0 (consistent with the empty-
        // capture rule in parseCaptureToDouble).
        // ExprTk-callable wrapper: implements num(N), num(N, P), and
        // num(N, P, V).
        //
        //   num(N)         -> capture N from the current match (legacy)
        //   num(N, P)      -> capture N from the match P matches ago
        //                     (P=0 = current match, P=1 = previous, ...).
        //                     Returns NaN when the lookup fails or the
        //                     captured text doesn't parse.
        //   num(N, P, V)   -> same as num(N, P) but V is the fallback
        //                     when the lookup fails or the result is not
        //                     finite.
        //
        // The "T|TT|TTT" arity-spec declares three overloads: 1, 2, or 3
        // Scalar arguments. ExprTk dispatches to operator() with the
        // matching parameter_list_t at compile time; we route on
        // parameters.size() in the implementation.
        class NumFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using scalar_t = typename generic_t::scalar_view;

            explicit NumFunction(ExprTkEngine* owner)
                : igenfunct_t("T|TT|TTT")
                , _owner(owner) {
            }

            double operator()(const std::size_t& psi,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        // ExprTk-callable wrapper: implements skip(). Arity zero, returns
        // 0.0 so it can sit inside a numeric expression (e.g. an if/else
        // branch), and signals via the engine's _wantSkip flag that the
        // current match should not be replaced. Mirrors LuaEngine's skip()
        // semantics so users get the same conditional-replace pattern in
        // both engines.
        class SkipFunction : public exprtk::ifunction<double> {
        public:
            explicit SkipFunction(ExprTkEngine* owner)
                : exprtk::ifunction<double>(0)   // arity = 0
                , _owner(owner) {
            }

            double operator()() override;

        private:
            ExprTkEngine* _owner;
        };

        // ExprTk-callable wrapper: implements txt(N), the string-side
        // counterpart to num(N). Returns the captured text at index N
        // as a string (txt(0) = full match, txt(1..N) = capture groups).
        // Built on igeneric_function rather than plain ifunction because
        // ifunction can only return doubles - and the whole point of
        // txt() is to surface the *string* form of a capture.
        //
        // Only meaningful inside an ExprTk return statement, e.g.
        //   (?='<' + txt(1) + '>')   (or simply (?=txt(1)) for one capture)
        //
        // The "T|TT|TTS" arity-spec declares three overloads:
        //   txt(N)         -> capture N from the current match (legacy)
        //   txt(N, P)      -> capture N text from the match P matches ago
        //                     (P=0 = current). Empty string on failure.
        //   txt(N, P, V)   -> same, with explicit fallback string V.
        // The e_rtrn_string flag tells ExprTk this function returns a
        // string, so it can be used in string contexts within an
        // expression (Section 15 of the ExprTk docs).
        class TxtFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using scalar_t = typename generic_t::scalar_view;
            using string_view_t = typename generic_t::string_view;

            explicit TxtFunction(ExprTkEngine* owner)
                : igenfunct_t("T|TT|TTS", igenfunct_t::e_rtrn_string)
                , _owner(owner) {
            }

            // Override for multi-arity e_rtrn_string mode: psi is the
            // parameter-sequence index (which overload was matched),
            // result receives the string, the numeric return is ignored.
            double operator()(const std::size_t& psi,
                std::string& result,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        // ---------------------------------------------------------------
        // Match-history readers
        //
        // Four functions that look back at previously processed matches:
        //   numout(N[, P[, V]])  -> block N's numeric output P matches ago
        //   txtout(N[, P[, V]])  -> block N's string  output P matches ago
        //   numprev([P[, V]])    -> same block's numeric output P matches ago
        //   txtprev([P[, V]])    -> same block's string  output P matches ago
        //
        // Block indices follow source order: each (?=...) in the template
        // is numbered 0, 1, 2, ...  After every successful, non-skipped
        // match, the engine snapshots the captures plus what each block
        // emitted, and pushes the snapshot into a ring buffer that the
        // four readers query.
        //
        // The "Z" arity marker is ExprTk's zero-parameter spec - the
        // arity-0 overloads of numprev / txtprev use it. The igeneric
        // overload that receives both the overload index (psi) and the
        // parameter list is the right hook for multi-arity functions.
        // ---------------------------------------------------------------

        class NumOutFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using generic_t = typename igenfunct_t::generic_type;
            using scalar_t = typename generic_t::scalar_view;

            explicit NumOutFunction(ExprTkEngine* owner)
                : igenfunct_t("T|TT|TTT")
                , _owner(owner) {
            }

            double operator()(const std::size_t& psi,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        class TxtOutFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using generic_t = typename igenfunct_t::generic_type;
            using scalar_t = typename generic_t::scalar_view;
            using string_view_t = typename generic_t::string_view;

            explicit TxtOutFunction(ExprTkEngine* owner)
                : igenfunct_t("T|TT|TTS", igenfunct_t::e_rtrn_string)
                , _owner(owner) {
            }

            double operator()(const std::size_t& psi,
                std::string& result,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        class NumPrevFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using generic_t = typename igenfunct_t::generic_type;
            using scalar_t = typename generic_t::scalar_view;

            explicit NumPrevFunction(ExprTkEngine* owner)
                : igenfunct_t("Z|T|TT")
                , _owner(owner) {
                exprtk::enable_zero_parameters(*this);  // allow numprev()
            }

            double operator()(const std::size_t& psi,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        class TxtPrevFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using generic_t = typename igenfunct_t::generic_type;
            using scalar_t = typename generic_t::scalar_view;
            using string_view_t = typename generic_t::string_view;

            explicit TxtPrevFunction(ExprTkEngine* owner)
                : igenfunct_t("Z|T|TS", igenfunct_t::e_rtrn_string)
                , _owner(owner) {
                exprtk::enable_zero_parameters(*this);  // allow txtprev()
            }

            double operator()(const std::size_t& psi,
                std::string& result,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        // ExprTk-callable wrapper: implements seq(start, increment), a
        // sequence generator that returns start, start+inc, start+2*inc,
        // ... over consecutive matches.
        //
        // Both arguments are optional and default to 1, so:
        //   seq()         -> 1, 2, 3, ...
        //   seq(10)       -> 10, 11, 12, ...
        //   seq(0, 10)    -> 0, 10, 20, ...
        //   seq(100, -10) -> 100, 90, 80, ...
        //
        // Built on ivararg_function so the variadic argument count can be
        // checked at call time rather than fixed at registration. The
        // result is start + (CNT - 1) * inc; CNT is read directly from
        // the engine's _varCNT member which is updated at the start of
        // each execute().
        class SeqFunction : public exprtk::ivararg_function<double> {
        public:
            explicit SeqFunction(ExprTkEngine* owner)
                : _owner(owner) {
                exprtk::enable_zero_parameters(*this);  // allow seq() with no args
            }

            double operator()(const std::vector<double>& args) override;

        private:
            ExprTkEngine* _owner;
        };

        // numcol(N) / numcol('name') - column value as double.
        // arity-spec "T|S": one argument, scalar (index) or string (header).
        // Dispatches to the host's CSV column accessors; returns NaN on
        // any failure (no CSV mode, missing column, non-numeric content).
        //
        // Multi-prototype functions ("T|S") route through the psi
        // variant of operator(); psi tells us which alternative the
        // parser matched (0=T, 1=S) but resolveCSVCell branches on the
        // actual parameter type anyway, so psi is unused here.
        class NumColFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;

            explicit NumColFunction(ExprTkEngine* owner)
                : igenfunct_t("T|S")
                , _owner(owner) {
            }

            double operator()(const std::size_t& /*psi*/,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        // txtcol(N) / txtcol('name') - column value as string. Same
        // dispatch as NumColFunction but returns the raw cell text;
        // only meaningful inside a return [...] list, mirroring txt().
        class TxtColFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;

            explicit TxtColFunction(ExprTkEngine* owner)
                : igenfunct_t("T|S", igenfunct_t::e_rtrn_string)
                , _owner(owner) {
            }

            double operator()(const std::size_t& /*psi*/,
                std::string& result,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        // isnum(x) - 1.0 if x is a finite number, 0.0 otherwise. Accepts
        // a scalar (finite check) or a string (parse-then-finite check).
        // The two paths converge: isnum(num(N)) and isnum(txt(N)) give
        // identical results because num() runs the same parseCaptureToDouble.
        class IsNumFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using scalar_t = typename generic_t::scalar_view;
            using string_t = typename generic_t::string_view;

            IsNumFunction() : igenfunct_t("T|S") {}

            double operator()(const std::size_t& psi,
                parameter_list_t parameters) override;
        };

        // rnd() / rnd(hi) / rnd(lo, hi) - pseudo-random numbers.
        //   rnd()         uniform real in [0, 1)
        //   rnd(hi)       integer in [1, hi] inclusive
        //   rnd(lo, hi)   integer in [lo, hi] inclusive
        // Engine is std::mt19937_64 seeded once at construction from
        // std::random_device via std::seed_seq with 4 words (good initial
        // state distribution per C++ standard guidance). rndseed(n) below
        // can reseed for reproducible sequences.
        class RndFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using scalar_t = typename generic_t::scalar_view;

            RndFunction();

            double operator()(const std::size_t& psi,
                parameter_list_t parameters) override;

            // Reseed for reproducibility. Used by RndSeedFunction.
            void reseed(std::uint64_t s) { _engine.seed(s); }

            // Draw from a normal distribution on the shared engine, so
            // rndseed() makes rndnorm() reproducible too. Used by
            // RndNormFunction.
            double nextNormal(double mean, double stddev);

        private:
            std::mt19937_64 _engine;
        };

        // rndseed(n) - reseed the rnd() generator for reproducible
        // sequences. Returns the seed value unchanged so it composes
        // cleanly in an expression.
        class RndSeedFunction : public exprtk::ifunction<double> {
        public:
            explicit RndSeedFunction(RndFunction* rnd)
                : exprtk::ifunction<double>(1), _rnd(rnd) {}

            double operator()(const double& seed) override;

        private:
            RndFunction* _rnd;
        };

        // rndnorm(mean, std) - Gaussian (normal) random number, drawn from
        // the same engine as rnd() so rndseed() makes it reproducible too.
        // A non-positive or non-finite std collapses to the mean (a
        // zero-width distribution), matching the recoverable-error style of
        // the other generators.
        class RndNormFunction : public exprtk::ifunction<double> {
        public:
            explicit RndNormFunction(RndFunction* rnd)
                : exprtk::ifunction<double>(2), _rnd(rnd) {}

            double operator()(const double& mean, const double& stddev) override;

        private:
            RndFunction* _rnd;
        };

        // now() - current Unix timestamp in seconds, with subsecond
        // fraction. Implemented as a live call (not cached per replace-all),
        // so chained calls inside a single match see slightly different
        // values. To freeze the value across a multi-step expression, store
        // it: var t := now(); ...
        class NowFunction : public exprtk::ifunction<double> {
        public:
            NowFunction() : exprtk::ifunction<double>(0) {}
            double operator()() override;
        };

        // today() - Unix timestamp at local midnight today (00:00:00 in
        // the system's local time zone). Useful for "seconds since
        // midnight" patterns or comparing dates without time-of-day.
        class TodayFunction : public exprtk::ifunction<double> {
        public:
            TodayFunction() : exprtk::ifunction<double>(0) {}
            double operator()() override;
        };

        // ExprTk-callable: todate(str, fmt) -> Unix timestamp.
        //
        // Parses str against the strftime-style fmt and returns the
        // resulting time as seconds-since-epoch. With a leading 'utc:'
        // keyword in fmt the result is treated as UTC; otherwise as
        // local time (matches our d: output spec).
        //
        // Returns NaN on parse failure or out-of-range fields, so a
        // bad input flows through the same recoverable-error dialog
        // as any other invalid-number result.
        //
        // Two string args, scalar return: "SS" arity-spec, plain
        // igeneric_function (no e_rtrn_string).
        class TodateFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            explicit TodateFunction(ExprTkEngine* owner)
                : igenfunct_t("SS")
                , _owner(owner) {
            }

            double operator()(parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        // Base-parsing built-in: hex/bin/oct string -> numeric.
        //
        // X2num(s)   takes a string, returns a scalar. Accepts the input
        //            case-insensitively and with or without the matching
        //            prefix; surrounding whitespace is trimmed.
        //            Invalid characters for the base yield NaN.
        //
        // The reverse direction (numeric -> base string) is provided by
        // the format spec '~ x' / '~ b' / '~ o', not a built-in.
        class Base2NumFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            Base2NumFunction(ExprTkEngine* owner, int base)
                : igenfunct_t("S")
                , _owner(owner)
                , _base(base) {
            }

            double operator()(parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
            int _base;
        };

        // Roman numerals: num2rom(n) / rom2num(s).
        //
        // num2rom: emits uppercase canonical form using subtractive
        //   pairs (IV, IX, XL, XC, CD, CM). Range 1..3999; outside
        //   that range, or for NaN/Inf inputs, returns empty string.
        //   Float inputs truncate toward zero.
        // rom2num: lenient parser. Accepts mixed case and tolerates
        //   non-canonical forms like "IIII" for 4. Invalid characters
        //   or surrounding garbage yield NaN.
        class Num2RomFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using scalar_t = typename generic_t::scalar_view;

            explicit Num2RomFunction(ExprTkEngine* owner)
                : igenfunct_t("T", igenfunct_t::e_rtrn_string)
                , _owner(owner) {
            }

            double operator()(std::string& result,
                parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        class Rom2NumFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            explicit Rom2NumFunction(ExprTkEngine* owner)
                : igenfunct_t("S")
                , _owner(owner) {
            }

            double operator()(parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        // ----- String pack -------------------------------------------------
        // Codepoint-based string helpers. Positions and lengths count UTF-8
        // codepoints, not bytes; indices are 1-based.

        // len(s) -> codepoint count.
        class LenFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            LenFunction() : igenfunct_t("S") {}

            double operator()(parameter_list_t parameters) override;
        };

        // find(s, needle) -> 1-based codepoint position of the first match,
        // 0 if not found. Empty needle returns 1.
        class FindFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            FindFunction() : igenfunct_t("SS") {}

            double operator()(parameter_list_t parameters) override;
        };

        // slice(s, start, n) -> n codepoints from 1-based position start.
        // start < 1, n < 1, or start past the end yield "". n is clamped
        // to the available remainder.
        class SliceFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            SliceFunction() : igenfunct_t("STT", igenfunct_t::e_rtrn_string) {}

            double operator()(std::string& result,
                parameter_list_t parameters) override;
        };

        // split(s, sep, i) -> the 1-based i-th field after splitting s on
        // sep. i out of range yields "". Empty sep returns s for i==1.
        // Consecutive or trailing separators produce empty fields.
        class SplitFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            SplitFunction() : igenfunct_t("SST", igenfunct_t::e_rtrn_string) {}

            double operator()(std::string& result,
                parameter_list_t parameters) override;
        };

        // trim/ltrim/rtrim(s) -> s with ASCII whitespace removed from both
        // ends / the left / the right.
        class TrimFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            // mode: 0 both, 1 left, 2 right.
            explicit TrimFunction(int mode)
                : igenfunct_t("S", igenfunct_t::e_rtrn_string), _mode(mode) {
            }

            double operator()(std::string& result,
                parameter_list_t parameters) override;

        private:
            int _mode;
        };

        // replace(s, from, to) -> s with every occurrence of from replaced
        // by to. Empty from returns s unchanged.
        class ReplaceFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            ReplaceFunction() : igenfunct_t("SSS", igenfunct_t::e_rtrn_string) {}

            double operator()(std::string& result,
                parameter_list_t parameters) override;
        };

        // reptxt(s, n) -> s repeated n times. n < 1 yields "". Oversized
        // output (beyond an internal ceiling) yields "".
        class ReptxtFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            ReptxtFunction() : igenfunct_t("ST", igenfunct_t::e_rtrn_string) {}

            double operator()(std::string& result,
                parameter_list_t parameters) override;
        };

        // tonum(s) -> s parsed as a number, NaN on failure. Accepts '.'
        // and ',' as decimal separator (the inverse pairing of isnum).
        class TonumFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            TonumFunction() : igenfunct_t("S") {}

            double operator()(parameter_list_t parameters) override;
        };

        // chr2num(c) -> Unicode codepoint of the first character of c,
        // NaN for empty or malformed input.
        class Chr2NumFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            Chr2NumFunction() : igenfunct_t("S") {}

            double operator()(parameter_list_t parameters) override;
        };

        // num2chr(n) -> the UTF-8 character for codepoint n. Surrogates,
        // negative values, and values above U+10FFFF yield "".
        class Num2ChrFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using scalar_t = typename generic_t::scalar_view;

            Num2ChrFunction() : igenfunct_t("T", igenfunct_t::e_rtrn_string) {}

            double operator()(std::string& result,
                parameter_list_t parameters) override;
        };

        // totxt(n) -> n as a string, same as the default number output.
        // totxt(n, fmt) -> n formatted with the '~ fmt' grammar; the last
        // parsed fmt is kept. An invalid fmt, or a text spec (t:...)
        // applied to a number, yields "".
        class TotxtFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using scalar_t = typename generic_t::scalar_view;
            using string_t = typename generic_t::string_view;

            TotxtFunction() : igenfunct_t("T|TS", igenfunct_t::e_rtrn_string) {}

            double operator()(const std::size_t& psi,
                std::string& result,
                parameter_list_t parameters) override;

        private:
            std::string      _lastFmt;
            FormatSpec::Spec _lastSpec;
        };

        // Runaway protection for templates and library bodies. ExprTk's
        // loop and vector-index checks report here and library calls test
        // the stack; a trip ends the evaluation, execute() stops the run.
        class RuntimeGuard final : public exprtk::loop_runtime_check,
                                   public exprtk::vector_access_runtime_check {
        public:
            RuntimeGuard();

            // Register the loop and vector checks with a parser (before compiling).
            void attach(parser_t& parser);

            // Per evaluation: clears the loop budget and any trip.
            void reset();

            void trip(const std::string& message);
            bool tripped() const { return !_message.empty(); }
            const std::string& message() const { return _message; }

            // True when a library call must not nest one level deeper.
            bool stackLow() const;

            bool check() override;
            void handle_runtime_violation(const loop_runtime_check::violation_context&) override;
            bool handle_runtime_violation(vector_access_runtime_check::violation_context&) override;

        private:
            std::uint64_t _iterations = 0;
            std::string   _message;
        };

        // ----- ecmd library plumbing ---------------------------------------
        //
        // A user-defined function loaded from a .elib file. One instance
        // per function. Holds a pre-compiled ExprTk expression (the user-
        // authored body) plus the argument slots bound to it by reference.
        //
        // Operation:
        //   - At Replace-All start, EcmdLibrary::load() builds one instance
        //     per function in the file.
        //   - ExprTk routes a call to this instance through operator(),
        //     where we marshal incoming params into the bound slots, run
        //     the inner expression, and hand back the result.
        //   - Re-entrancy: each operator() saves the current slot values
        //     before overwriting them and restores them on return, so a
        //     function can call itself (recursion) or call another ecmd
        //     function that calls it back (mutual recursion).
        //
        // The two operator() overloads cover scalar and string return
        // respectively; which one ExprTk picks depends on the rtrn_type
        // we declared in the igeneric_function constructor.
        class EcmdFunctionInstance : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;

            EcmdFunctionInstance(const EcmdParser::FunctionDef& def, RuntimeGuard& guard);

            // Register the per-instance inner symbol table (for the bound
            // argument slots), the shared library symbol table (so cross-
            // calls to other ecmd functions resolve) and the engine's
            // built-ins. Must be called before compileBody().
            void prepareSymbolTables(symbol_table_t& libTable, symbol_table_t& builtins);

            // Compile the user-authored body string. Must run after
            // prepareSymbolTables(), and after every function in the
            // library has been registered in libTable so cross-call name
            // lookups succeed at compile time.
            bool compileBody(parser_t& parser, std::string& errorOut);

            // Scalar-return path (declared when returnType == 'T').
            double operator()(parameter_list_t parameters) override;

            // String-return path (declared when returnType == 'S').
            double operator()(std::string& result,
                parameter_list_t parameters) override;

            const std::string& name() const { return _name; }

        private:
            // Build the ExprTk parameter-sequence string ("T", "S", "TS",
            // ...) from the parameter type list.
            static std::string makeParamSequence(
                const std::vector<EcmdParser::ParamDef>& params);

            static igenfunct_t::return_type makeReturnType(
                EcmdParser::ValueType rt);

            // False when the guard tripped or the stack is nearly used up;
            // the call then returns NaN or "" without running the body.
            bool mayRun();

            // Snapshot of all argument slots before a call, kept so the
            // restore step can put them back exactly as they were. Holds
            // values, not references, so it survives even when the slot
            // is overwritten by a recursive call.
            struct ArgSnapshot {
                std::vector<double>      scalars;
                std::vector<std::string> strings;
            };

            // Save current slot values, then write the incoming params
            // into them. Shared between the scalar and string overloads.
            void marshalArgs(parameter_list_t parameters, ArgSnapshot& out);

            // Restore slot values from a prior snapshot, consuming it in
            // the same order the marshal pushed entries.
            void restoreArgs(std::size_t paramCount, ArgSnapshot& snapshot);

            std::string                                 _name;
            std::string                                 _body;
            RuntimeGuard&                               _guard;

            symbol_table_t                              _innerSymbols;
            expression_t                                _innerExpr;

            // Argument slots, bound into _innerSymbols by reference.
            // unique_ptrs because vector<T>::push_back may relocate the
            // backing buffer and invalidate ExprTk's reference bindings.
            std::vector<std::unique_ptr<double>>        _scalarSlots;
            std::vector<std::unique_ptr<std::string>>   _stringSlots;

            // Routing: for each parameter, kind (scalar/string) and index
            // into the matching slot vector. Used by operator() to copy
            // the i-th incoming param into the right slot.
            struct ArgRoute {
                bool        isString;
                std::size_t slotIndex;
            };
            std::vector<ArgRoute>                       _argRoutes;
        };

        // Owns all ecmd functions loaded for the current document. Lifetime
        // is one document of a run: re-created in beginDocument(). The library's own
        // symbol_table is what holds the function registrations; the
        // outer engine expression registers this table alongside the
        // engine's tables so user-written (?=...) blocks can call any
        // loaded function. Bodies see the built-ins, not the match-bound
        // symbols: the history analysis only sees templates.
        class EcmdLibrary {
        public:
            EcmdLibrary(symbol_table_t& matchSymbols, symbol_table_t& builtins,
                RuntimeGuard& guard);

            // Returns the library's symbol_table. The engine registers
            // this against every compiled (?=...) expression so calls to
            // ecmd-loaded functions resolve at compile time.
            symbol_table_t& symbolTable() { return _libTable; }

            // Load every function from the parsed file. Two-pass:
            //  1) construct and register all instances at the library's
            //     symbol_table (empty bodies still uncompiled).
            //  2) compile each body. Since all names are now visible in
            //     _libTable, cross-calls and recursion resolve.
            // Returns false on any parser, registration, or compile
            // failure, with errorOut filled by an actionable message.
            bool load(const std::string& fileContent,
                const std::string& sourceLabel,
                std::string& errorOut);

            bool empty() const { return _instances.empty(); }

        private:
            // True when table already knows name as a variable or function.
            static bool hasName(const symbol_table_t& table, const std::string& name);

            symbol_table_t&                                      _matchSymbols;
            symbol_table_t&                                      _builtins;
            RuntimeGuard&                                        _guard;
            symbol_table_t                                       _libTable;
            std::vector<std::unique_ptr<EcmdFunctionInstance>>   _instances;
            // Contents loaded for this document; the same library again is a no-op.
            std::unordered_set<std::string>                      _loaded;
            // Parser is owned by the library so its diagnostic state
            // doesn't leak across loads from different files.
            parser_t                                             _parser;
        };

        // ExprTk-callable: loadlib("path") -> 0. The user invokes this from
        // an empty-Find init slot to load a library of functions for the
        // current document of the run.
        //
        // One string arg, scalar return: "S" arity-spec, plain
        // igeneric_function (no e_rtrn_string). The return value (always
        // 0.0) is the same convention skip() uses - the meaningful effect
        // is the side-effect of loading the file.
        class EcmdLoaderFunction : public exprtk::igeneric_function<double> {
        public:
            using igenfunct_t = exprtk::igeneric_function<double>;
            using generic_t = typename igenfunct_t::generic_type;
            using parameter_list_t = typename igenfunct_t::parameter_list_t;
            using string_t = typename generic_t::string_view;

            explicit EcmdLoaderFunction(ExprTkEngine* owner)
                : igenfunct_t("S")
                , _owner(owner) {
            }

            double operator()(parameter_list_t parameters) override;

        private:
            ExprTkEngine* _owner;
        };

        // Read `utf8Path` from disk and feed its contents into the
        // current ecmd library. Errors flow through reportError() with
        // the path mentioned in the diagnostic.
        // Loads a .elib library at eval time. Returns false on any
        // failure (unreadable path, parse error); the failure is also
        // latched in _loadlibFailed so execute() can abort the run with a
        // single diagnostic instead of letting dependent expressions raise
        // follow-up "undefined symbol" errors.
        bool loadEcmdFile(const std::string& utf8Path);

        // ----- state -------------------------------------------------------

        IFormulaEngineHost* _host;

        // ExprTk plumbing. _matchSymbols holds what depends on the current
        // match (CNT, num, txt, history readers, skip, loadlib, ...);
        // _builtinSymbols the functions usable everywhere, library
        // bodies included (string pack, conversions, rnd, now, ...).
        RuntimeGuard                _guard;
        symbol_table_t              _matchSymbols;
        symbol_table_t              _builtinSymbols;
        parser_t                    _parser;

        // Per-segment output spec, in lockstep with the expressions.
        // hasSpec=false means no "~ spec" suffix; engine uses formatDouble().
        // isString=true means the root node is string-producing (e.g.
        // (?=num2rom(num(1))) or (?='abc')); the engine reads the string
        // directly via expression_helper::get_string() instead of value().
        struct SegmentSpec {
            bool hasSpec = false;
            bool isString = false;
            FormatSpec::Spec spec;
        };

        // One compiled template: its segments, the compiled block
        // expressions and specs (in lockstep, by segment index) and the
        // history dimensions from the analyzer.
        struct CompiledTemplate {
            ExprTkPatternParser::ParseResult parsed;
            std::vector<expression_t>        expressions;
            std::vector<SegmentSpec>         specs;
            std::size_t histLookback = 0;
            std::size_t histCaps = 0;
            std::size_t histBlocks = 0;
        };

        // Parse and compile scriptUTF8 into out. Errors are reported to
        // the host; returns false then.
        bool compileTemplate(const std::string& scriptUTF8, CompiledTemplate& out);

        // Compiled templates of this document, keyed by script, so rules that
        // take turns (one-pass) compile once. Cleared in beginDocument(): the
        // library functions they call change between documents.
        std::unordered_map<std::string, CompiledTemplate> _templates;
        CompiledTemplate* _active = nullptr;

        // Variables registered with the symbol table. Held as members
        // (not locals) because ExprTk binds them by reference - they must
        // outlive every expression that uses them.
        double _varCNT = 0.0;
        double _varLCNT = 0.0;
        double _varLINE = 0.0;
        double _varLPOS = 0.0;
        double _varAPOS = 0.0;
        double _varCOL = 0.0;
        double _varHIT = 0.0;

        // Captures are pre-parsed once per execute() into doubles. The
        // NumFunction reads from this vector. Index 0 holds the full
        // match (FormulaVars::MATCH); index 1..N the capture groups.
        std::vector<double> _captures;

        // String form of the capture groups, kept alongside the numeric
        // _captures so TxtFunction can hand them to ExprTk return-list
        // entries. Index 0 is *not* used here (txt(0) reads _strMATCH
        // directly); slots 0..N-1 hold capture[1..N].
        std::vector<std::string> _captureStrings;

        // Capture-slot snapshot for the history ring. Built once per
        // successful, non-skipped match from _strMATCH + _captureStrings,
        // then swapped into the ring by pushSwap (so its string buffers
        // rotate with the entry that was just evicted, preserving
        // capacity across matches with no allocation in steady state).
        // Index 0 = the full match; index 1..N = capture groups.
        std::vector<CaptureSlot> _captureSlotsForHistory;

        // Holds the current match's string-side metadata for ExprTk's
        // string-typed symbol table entries. ExprTk binds string vars by
        // reference (Section 13 of the ExprTk docs), so these have to
        // live as long as the registered expressions.
        std::string _strMATCH;
        std::string _strFPATH;
        std::string _strFNAME;

        // Per-match flags, reset at the start of each execute().
        // _wantStop, _skipAllErrors and _errorSkipCount live in
        // IFormulaEngine and are reset by the base beginRun() / per-match
        // by execute() (for _wantStop).
        bool _wantSkip = false;          // set by skip() in the formula
        bool _outputHadInvalid = false;  // set when NaN or Inf reaches the output

        // The num() callable, registered with the symbol table.
        NumFunction _numFunction;

        // The skip() callable, also registered with the symbol table.
        SkipFunction _skipFunction;

        // The txt() callable for string-typed capture access (used
        // inside ExprTk return lists).
        TxtFunction _txtFunction;

        // The seq() callable for sequence generation across matches.
        SeqFunction _seqFunction;

        // Match-history readers: numout/txtout read a specific block's
        // output P matches ago; numprev/txtprev are the same-block
        // shorthand (block index is the running block).
        NumOutFunction  _numOutFunction;
        TxtOutFunction  _txtOutFunction;
        NumPrevFunction _numPrevFunction;
        TxtPrevFunction _txtPrevFunction;

        // CSV column access via the host (numcol/txtcol).
        NumColFunction _numColFunction;
        TxtColFunction _txtColFunction;

        // isnum(x) - finite check, accepts scalars and strings.
        IsNumFunction _isNumFunction;

        // rnd() / rnd(hi) / rnd(lo, hi) and rndseed(n). RndSeedFunction
        // holds a pointer to _rndFunction to reseed its engine in place.
        RndFunction _rndFunction;
        RndSeedFunction _rndSeedFunction;
        RndNormFunction _rndNormFunction;

        // now() and today() - current time built-ins.
        NowFunction _nowFunction;
        TodayFunction _todayFunction;

        // The todate(str, fmt) callable for string-to-timestamp
        // parsing - the inverse of d:fmt output.
        TodateFunction _todateFunction;

        // Base-parsing built-ins: hex/bin/oct string -> numeric. The
        // parameterised class carries its base (16/2/8) so one operator()
        // handles all three names. The reverse direction (numeric -> base
        // string) is covered by the format spec '~ x' / '~ b' / '~ o'.
        Base2NumFunction _hex2numFunction;
        Base2NumFunction _bin2numFunction;
        Base2NumFunction _oct2numFunction;

        // Roman numeral conversions. Separate classes because Roman
        // is not a positional system - the parameterised Base*Function
        // pattern doesn't fit.
        Num2RomFunction _num2romFunction;
        Rom2NumFunction _rom2numFunction;

        // String pack.
        LenFunction _lenFunction;
        FindFunction _findFunction;
        SliceFunction _sliceFunction;
        SplitFunction _splitFunction;
        TrimFunction _trimFunction;
        TrimFunction _ltrimFunction;
        TrimFunction _rtrimFunction;
        ReplaceFunction _replaceFunction;
        ReptxtFunction _reptxtFunction;
        TonumFunction _tonumFunction;
        Chr2NumFunction _chr2numFunction;
        Num2ChrFunction _num2chrFunction;
        TotxtFunction _totxtFunction;

        // The loadlib("path") loader callable, registered with the symbol
        // table at initialize().
        EcmdLoaderFunction _ecmdLoaderFunction;

        // The set of user functions loaded for the current document.
        // Discarded and re-created in beginDocument() so .elib files are
        // re-read fresh for each document. Null between shutdown() and the next
        // initialize().
        std::unique_ptr<EcmdLibrary> _ecmdLibrary;

        // Latch for a failed loadlib(). Set by loadEcmdFile()
        // when a library cannot be loaded, checked by execute() right after
        // eval to abort the run with one structural error. Reset in
        // beginDocument().
        bool        _loadlibFailed = false;
        std::string _loadlibError;

        // -----------------------------------------------------------------
        // Match-history storage
        //
        // The ring is sized at compile time from the analyzer's findings
        // (HistoryAnalysis::maxLookbackDepth). When no template uses
        // history, depth stays at 0 and pushSwap() is a no-op.
        //
        // _currentBlockOutputs records each (?=...) block's emission
        // (number or string, tagged) as the block evaluates within a
        // single match. After every successful, non-skipped match,
        // execute() pushes the captures + the block-output snapshot
        // into _history (which swaps them in - no copy).
        //
        // _currentBlockIndex tracks which block is currently evaluating,
        // so numprev / txtprev know their implicit n.
        // -----------------------------------------------------------------
        MatchHistory                _history;

        // Per-rule history shelf: rings survive script switches in
        // interleaved runs (one-pass / step). Keyed by FormulaVars.RULE.
        static constexpr std::size_t NO_RULE = static_cast<std::size_t>(-1);
        struct ShelvedHistory { std::string script; MatchHistory ring; std::size_t capCap = 0; };
        std::unordered_map<std::size_t, ShelvedHistory> _historyShelf;
        std::size_t _activeHistRule = NO_RULE;
        std::vector<BlockOutput>    _currentBlockOutputs;
        std::size_t                 _currentBlockIndex = 0;

        // Cached capture-index ceiling from the history analyzer. Used
        // to right-size each match's capture vector before push so the
        // history slots never grow during eval.
        std::size_t _historyCaptureCap = 0;

        // Lookup helpers shared by the four history readers. Defined in
        // the .cpp to keep the header lean. Each returns success/failure
        // plus the read value; routing of the v-fallback happens in the
        // caller because the fallback type differs (numeric vs. string).
        bool lookupCaptureAt(long long n,
            long long pLookback,
            double& out) const;

        bool lookupCaptureAt(long long n,
            long long pLookback,
            std::string& out) const;

        bool lookupBlockOutputAt(long long n,
            long long pLookback,
            double& out) const;

        bool lookupBlockOutputAt(long long n,
            long long pLookback,
            std::string& out) const;
    };

} // namespace MultiReplaceEngine