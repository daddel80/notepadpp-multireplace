// This file is part of the MultiReplace plugin for Notepad++.
// Copyright (C) 2023 Thomas Knoefel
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

#include "LanguageMapping.h"
#include "ListColumns.h"
#include "StaticDialog/resource.h"

const LangKV ENGLISH_PAIRS[] = {
{ L"panel_find_what", L"Find what:" },
{ L"panel_replace_with", L"Replace with:" },
{ L"panel_match_whole_word_only", L"Match whole word only" },
{ L"panel_match_case", L"Match case" },
{ L"panel_formula_support", L"Formula Support" },
{ L"engine_name_lua", L"Lua" },
{ L"engine_name_exprtk", L"ExprTk" },
{ L"tooltip_engine_selector", L"Active engine: $REPLACE_STRING. Click to change." },
{ L"panel_replace_at_matches", L"Replace matches:" },
{ L"panel_wrap_around", L"Wrap around" },
{ L"panel_search_mode", L"Search Mode" },
{ L"panel_normal", L"Normal" },
{ L"panel_extended", L"Extended (\\n, \\r, \\t, \\0, \\x...)" },
{ L"panel_regular_expression", L"Regular expression" },
{ L"panel_scope", L"Scope" },
{ L"panel_all_text", L"All Text" },
{ L"panel_selection", L"Selection" },
{ L"panel_csv", L"CSV" },
{ L"panel_cols", L"Cols:" },
{ L"panel_delim", L"Delim:" },
{ L"panel_quote", L"Quote:" },
{ L"panel_add_into_list", L"Add into List" },
{ L"panel_replace_all", L"Replace All" },
{ L"panel_replace", L"Replace" },
{ L"panel_find_all", L"Find All" },
{ L"panel_find_next", L"Find Next"},
{ L"panel_mark_matches", L"Mark Matches" },
{ L"panel_mark_matches_small", L"Mark Matches"},
{ L"panel_clear_all_marks", L"Clear all marks" },
{ L"panel_load_list", L"Load List" },
{ L"panel_save_list", L"Save List" },
{ L"panel_save_as", L"Save As..." },
{ L"panel_save_a_copy", L"Save a Copy..." },
{ L"panel_save_all", L"Save All" },
{ L"panel_help", L"?" },
{ L"panel_replace_in_files", L"Replace in Files" },
{ L"panel_find_in_files", L"Find in Files" },
{ L"panel_find_replace_in_files", L"Find/Replace in Files" },
{ L"panel_replace_in_docs", L"Replace in Open Documents" },
{ L"panel_find_in_docs", L"Find in Open Documents" },
{ L"panel_find_replace_in_docs", L"Find/Replace in Open Documents" },
{ L"panel_all_documents", L"All documents" },
{ L"panel_tab_color", L"Tab color:" },
{ L"panel_tab_color_any", L"Any" },
{ L"panel_tab_color_marked", L"Marked (any color)" },
{ L"panel_tab_color_1", L"Color 1" },
{ L"panel_tab_color_2", L"Color 2" },
{ L"panel_tab_color_3", L"Color 3" },
{ L"panel_tab_color_4", L"Color 4" },
{ L"panel_tab_color_5", L"Color 5" },
{ L"panel_tab_color_n", L"Color $REPLACE_STRING" },
{ L"panel_directory", L"Directory:" },
{ L"panel_filter", L"Filter:" },
{ L"panel_in_subfolders", L"In all sub-folders" },
{ L"panel_in_hidden_folders", L"In hidden folders" },
{ L"panel_cancel_replace", L"Cancel" },

// File Dialog
{ L"filetype_all_files", L"All Files (*.*)" },
{ L"filetype_mrl", L"MultiReplace Lists (*.mrl)" },
{ L"filetype_csv_excel", L"CSV (Excel) (*.csv)" },

// Legacy .csv list migration
{ L"legacy_csv_title", L"MultiReplace - List Format Changed" },
{ L"legacy_csv_instruction", L"Rename this file from .csv to .mrl, then load it again" },
{ L"legacy_csv_message", L"This .csv file is an older MultiReplace list, not an Excel CSV file. MultiReplace lists now use the .mrl extension." },

// Tooltips
{ L"tooltip_replace_all", L"Replace All" },
{ L"tooltip_2_buttons_mode", L"2 buttons mode" },
{ L"tooltip_columns", L"Columns: '1,3,5-12'" },
{ L"tooltip_delimiter", L"Delimiter: Single/combined chars, \\t for Tab" },
{ L"tooltip_quote", L"Quote: ' or \" or none" },
{ L"tooltip_replace_at_matches", L"Replace at matches (Replace All only): '1,3,5-12'" },
{ L"tooltip_sort_descending", L"Sort Descending" },
{ L"tooltip_sort_ascending", L"Sort Ascending" },
{ L"tooltip_drop_columns", L"Drop Columns" },
{ L"tooltip_copy_columns", L"Copy Columns to Clipboard" },
{ L"tooltip_column_highlight", L"Column highlight: On/Off" },
{ L"tooltip_column_tabs", L"Column Alignment: On/Off" },
{ L"tooltip_copy_marked_text", L"Copy Marked Text" },
{ L"tooltip_save", L"Save List" },
{ L"tooltip_enable_list", L"Enable list (Ctrl+L). Right-click for options." },
{ L"tooltip_disable_list", L"Disable list (Ctrl+L). Right-click for options." },
{ L"tooltip_filter_help", L"Separate patterns with semicolons (;)\n\nFind in specific file types:\n*.cpp; *.h; *.txt\n\nExclude file patterns:\n*.*; !*.exe; !*.obj; !*.log\n\nMatch a specific filename:\nmy report.txt\n\nExclude folders (in Files mode):\n*.*; !\\tests\\; !\\bin*\n\nExclude folders recursively:\n*.*; !+\\log*" },
{ L"tooltip_tab_color", L"Only tabs with this color. In Notepad++, right-click a tab and choose 'Apply Color to Tab'." },
{ L"tooltip_report_template_help", L"Available placeholders:\n\nData fields:\n  %FIND%              - Find what\n  %REPLACE%       - Replace with\n  %COMMENT%    - Comments\n  %FCOUNT%        - Matches\n  %RCOUNT%        - Replaced\n  %MODIFIED%      - Modified\n\nRow info:\n  %ROW%              - Row number\n  %SEL%                 - Enabled (1/0)\n\nOptions:\n  %REGEX%           - Regular expression (1/0)\n  %CASE%             - Match case (1/0)\n  %WORD%           - Match whole word only (1/0)\n  %EXT%                - Extended (1/0)\n  %VAR%               - Formula Support (1/0)\n\nUse \\t for tab delimiter" },
{ L"tooltip_all_from_cursor_help", L"Only when 'Wrap around' is off, and not for runs over open documents or files." },
{ L"tooltip_move_up", L"Move selected rows up (Ctrl+Up)" },
{ L"tooltip_move_down", L"Move selected rows down (Ctrl+Down)" },
{ L"tooltip_bookmark_matches", L"Bookmark matched lines" },
{ L"tooltip_replaced_before", L"Before:" },
{ L"tooltip_replaced_empty", L"(empty)" },
{ L"tooltip_replacement_position", L"$REPLACE_STRING1 of $REPLACE_STRING2" },
{ L"tooltip_replaced_by", L"List entry #$REPLACE_STRING" },
{ L"tooltip_replaced_by_pattern", L"List entry #$REPLACE_STRING:" },
{ L"tooltip_replaced_by_tab", L"List entry #$REPLACE_STRING1 ($REPLACE_STRING2)" },
{ L"tooltip_replaced_by_tab_pattern", L"List entry #$REPLACE_STRING1 ($REPLACE_STRING2):" },
{ L"tooltip_find_duplicates", L"Find Duplicates" },

// header entries
{ L"header_find_count", L"Matches" },
{ L"header_replace_count", L"Replaced" },
{ L"header_find", L"Find" },
{ L"header_replace", L"Replace" },
{ L"header_comments", L"Comments" },
{ L"header_timestamp", L"Modified" },
{ L"header_delete_button", L"Delete Button" },
{ L"header_whole_word", L"W" },
{ L"header_match_case", L"C" },
{ L"header_formula_support", L"F" },
{ L"header_extended", L"E" },
{ L"header_regex", L"R" },

// tooltip entries
{ L"tooltip_header_whole_word", L"Whole Word" },
{ L"tooltip_header_match_case", L"Match Case" },
{ L"tooltip_header_formula_support", L"Formula Support" },
{ L"tooltip_header_extended", L"Extended" },
{ L"tooltip_header_regex", L"Regex" },

// SplitButton entries
{ L"split_menu_replace_all", L"Replace All" },
{ L"split_menu_replace_in_docs", L"Replace All in Open Documents" },
{ L"split_menu_replace_all_in_files", L"Replace All in Files" },
{ L"split_menu_debug_mode", L"Debug Mode" },
{ L"split_button_replace_all", L"Replace All" },
{ L"split_button_replace_in_docs", L"Replace in Docs" },
{ L"split_button_replace_all_in_files", L"Replace in Files" },
{ L"split_menu_find_all", L"Find All" },
{ L"split_menu_find_in_docs", L"Find All in Open Documents" },
{ L"split_menu_find_all_in_files", L"Find All in Files" },
{ L"split_button_find_all", L"Find All" },
{ L"split_button_find_in_docs", L"Find in Docs" },
{ L"split_button_find_all_in_files", L"Find in Files" },

// Static Status message entries
{ L"status_duplicate_entry", L"Duplicate entry added (entries: $REPLACE_STRING)." },
{ L"status_value_added", L"Value added to the list (entries: $REPLACE_STRING)." },
{ L"status_one_row_deleted", L"1 row deleted." },
{ L"status_column_marks_cleared", L"Column marks cleared." },
{ L"status_all_marks_cleared", L"All marks cleared." },
{ L"status_mark_replacements_on", L"Replacements will be marked. Hover over a mark to see the text it replaced." },
{ L"status_cannot_replace_read_only", L"Cannot replace. Document is read-only." },
{ L"status_no_find_string", L"No 'Find what' text entered. Please provide a value to add to the list." },
{ L"status_no_rows_selected_to_shift", L"No rows selected to shift." },
{ L"status_add_values_or_uncheck", L"Add values into the list or disable the list." },
{ L"status_no_occurrence_found", L"No occurrence found." },
{ L"status_found_text_not_replaced", L"Found text was not replaced." },
{ L"status_replace_one_next_found", L"Replace: 1 occurrence replaced. Next found." },
{ L"status_replace_one_none_left", L"Replace: 1 occurrence replaced. None left." },
{ L"status_replace_one", L"Replace: 1 occurrence replaced." },
{ L"status_no_entries_selected", L"Select entries in the list or disable the list." },
{ L"status_no_matches_found", L"No matches found." },
{ L"status_no_text_to_copy", L"No text to copy." },
{ L"status_failed_to_copy", L"Failed to copy to Clipboard." },
{ L"status_failed_allocate_memory", L"Failed to allocate memory for Clipboard." },
{ L"status_invalid_column_or_delimiter", L"Invalid column or delimiter data." },
{ L"status_missing_column_or_delimiter_data", L"Column data or delimiter data is missing" },
{ L"status_invalid_range_in_column_data", L"Invalid range in column data" },
{ L"status_missing_match_selection", L"Match selection data is missing" },
{ L"status_invalid_range_in_match_data", L"Invalid range in match selection" },
{ L"status_extended_delimiter_empty", L"Extended delimiter is empty" },
{ L"status_invalid_quote_character", L"Invalid quote character. Use \" or ' or leave it empty." },
{ L"status_unable_to_save_file", L"Error: Unable to open or write to file." },
{ L"status_saved_items_to_csv", L"$REPLACE_STRING items saved to CSV." },
{ L"status_saved_items_to_mrl", L"$REPLACE_STRING items saved to MRL." },
{ L"status_save_all_done", L"$REPLACE_STRING list(s) saved." },
{ L"status_save_all_errors", L"$REPLACE_STRING1 list(s) saved, $REPLACE_STRING2 failed." },
{ L"status_save_all_nothing", L"No unsaved changes." },
{ L"status_no_valid_items_in_csv", L"No valid items found in the CSV file." },
{ L"status_invalid_column_count", L"File not loaded! Invalid number of columns in CSV file." },
{ L"status_invalid_data_in_columns", L"File not loaded! Invalid data found in CSV columns." },
{ L"status_not_found_in_list", L"No list entry contains this text." },
{ L"status_enable_list", L"List mode enabled. Actions will use list entries." },
{ L"status_enable_list_count", L"List mode: $REPLACE_STRING1 of $REPLACE_STRING2 entries enabled." },
{ L"status_enable_list_empty", L"List mode: list is empty." },
{ L"status_disable_list", L"List mode disabled. Actions will use 'Find what' and 'Replace with' fields." },
{ L"status_no_rows_selected_to_delete", L"No rows selected to delete." },
{ L"status_invalid_indices", L"Invalid row indices." },
{ L"status_error_hidden_buffer", L"Error creating hidden buffer for processing." },
{ L"status_error_invalid_directory", L"The specified directory is invalid or does not exist." },
{ L"status_error_scanning_directory", L"Error scanning directory: $REPLACE_STRING" },
{ L"status_replace_summary", L"Replace in files: $REPLACE_STRING1 of $REPLACE_STRING2 file(s) modified." },
{ L"status_replace_in_docs_summary", L"Replace in documents: $REPLACE_STRING occurrences replaced." },
{ L"status_rows_sorted", L"Rows sorted." },
{ L"status_sort_restored", L"Original order restored." },
{ L"status_sort_order_lost", L"Original order discarded, it no longer matched the text." },
{ L"status_tandem_enabled", L"Tandem mode enabled." },
{ L"status_tandem_disabled", L"Tandem mode disabled." },
{ L"status_occurrences_found", L"$REPLACE_STRING occurrences found." },
{ L"status_canceled", L"Canceled" },
{ L"status_debug_document_changed", L"Replace stopped: the document changed during debugging." },
{ L"status_discovering_files", L"Discovering files... ($REPLACE_STRING)" },
{ L"status_scan_progress", L"Progress: [$REPLACE_STRING%]" },
{ L"status_scan_skipped", L" $REPLACE_STRING1 file(s) skipped: $REPLACE_STRING2." },
{ L"status_scan_unreadable_folders", L" $REPLACE_STRING folder(s) unreadable." },
{ L"status_duplicates_skipped", L" $REPLACE_STRING duplicate list row(s) skipped." },
{ L"status_replace_open_unsaved", L" $REPLACE_STRING of them in open document(s), not saved." },
{ L"status_docs_filtered", L" $REPLACE_STRING1 document(s) searched, $REPLACE_STRING2 excluded by filter." },
{ L"status_tabs_inserted", L"Flow Tabs: INSERTED." },
{ L"status_tabs_removed", L"Flow Tabs: REMOVED." },
{ L"status_tabs_aligned", L"Flow Tabs: ALIGNED." },
{ L"status_nothing_to_align", L"Flow Tabs: nothing to align." },
{ L"status_tabs_aligning", L"Flow Tabs: aligning ..." },
{ L"status_tabs_removing", L"Flow Tabs: removing ..." },
{ L"status_tabs_read_only", L"Flow Tabs: the document is read-only." },
{ L"status_no_free_indicator", L"Notepad++ has no free indicator left: other plugins use all of them." },
{ L"status_tabs_in_use", L"Flow Tabs: another plugin already sets the tab stops of this document." },
{ L"status_tabs_undo_reset", L"Flow Tabs: undo history cleared, it no longer matched the text." },
{ L"status_no_selection", L"No text selected." },
{ L"status_select_area_first", L"Please select an area first." },
{ L"status_report_failed", L"Copy Report to clipboard failed." },
{ L"status_no_results_linked", L"No results linked to this entry – run Find All." },
{ L"status_match_position", L"Match $REPLACE_STRING1/$REPLACE_STRING2" },
{ L"status_wrapped_to_first", L"Wrapped to first match" },
{ L"status_wrapped_to_last", L"Wrapped to last match" },
{ L"status_wrapped_to_first_of", L"Wrapped to match $REPLACE_STRING1/$REPLACE_STRING2" },
{ L"status_wrapped_to_last_of", L"Wrapped to match $REPLACE_STRING1/$REPLACE_STRING2" },
{ L"status_scope_in_selection", L" (in Selection)" },

// Dynamic Status Messages
{ L"status_rows_shifted", L"$REPLACE_STRING rows successfully shifted." },
{ L"status_rows_deleted", L"$REPLACE_STRING rows deleted." },
{ L"status_layout_applied_to_tabs", L"Column layout applied to $REPLACE_STRING other tab(s)." },
{ L"status_occurrences_replaced", L"$REPLACE_STRING occurrences were replaced." },
{ L"status_occurrences_replaced_one_pass", L"$REPLACE_STRING occurrences were replaced in one pass." },
{ L"status_no_matches_found_for", L"No matches found for '$REPLACE_STRING'." },
{ L"status_actual_position", L"Current position $REPLACE_STRING" },
{ L"status_items_loaded_from_csv", L"$REPLACE_STRING items loaded from CSV." },
{ L"status_items_loaded_from_mrl", L"$REPLACE_STRING items loaded from MRL." },
{ L"status_occurrences_marked", L"$REPLACE_STRING occurrences were marked." },
{ L"status_items_copied_to_clipboard", L"$REPLACE_STRING items copied to Clipboard." },
{ L"status_deleted_fields_count", L"Deleted $REPLACE_STRING fields." },
{ L"status_line_and_column_position", L"(Line: $REPLACE_STRING1, Column: $REPLACE_STRING2)" },
{ L"status_unable_to_open_file", L"Failed to open the file: $REPLACE_STRING" },
{ L"status_tab_not_found", L"Tab not found: $REPLACE_STRING" },
{ L"status_no_data_for_duplicates", L"No data rows to check for duplicates." },
{ L"status_no_duplicates_found", L"No duplicates found." },
{ L"status_duplicates_deleted", L"Deleted $REPLACE_STRING duplicate rows." },
{ L"status_document_modified_delete_cancelled", L"Document was modified. Deletion canceled." },

// MessageBox Titles
{ L"msgbox_title_error", L"Error" },
{ L"msgbox_title_confirm", L"Confirm" },
{ L"msgbox_title_formula_support_syntax_error", L"Formula Support: Compile Error" },
{ L"msgbox_title_formula_support_execution_error", L"Formula Support: Runtime Error" },
{ L"msgbox_title_save_list", L"Save list" },
{ L"msgbox_title_reload", L"Reload" },
{ L"msgbox_title_warning", L"Warning" },
{ L"msgbox_title_info", L"Info" },

{ L"msgbox_title_create_file", L"Create file" },
{ L"msgbox_prompt_create_file", L"$REPLACE_STRING doesn't exist. Create it?" },
{ L"msgbox_error_create_file", L"Cannot create the file $REPLACE_STRING" },

// MessageBox Messages
{ L"msgbox_confirm_replace_all", L"Are you sure you want to replace all occurrences in all open documents?" },
{ L"msgbox_confirm_replace_docs", L"Are you sure you want to replace all occurrences in $REPLACE_STRING1 of $REPLACE_STRING2 open documents?" },
{ L"msgbox_confirm_delete_columns", L"Are you sure you want to delete $REPLACE_STRING column(s)?" },
{ L"msgbox_error_saving_settings", L"An error occurred while saving the settings:<br/>$REPLACE_STRING" },
{ L"msgbox_engine_error_body", L"List entry #$REPLACE_STRING1 ($REPLACE_STRING2) - Compile Error:<br/>$REPLACE_STRING3" },
{ L"msgbox_engine_error_body_no_list", L"Formula ($REPLACE_STRING1) - Compile Error:<br/>$REPLACE_STRING2" },
{ L"msgbox_formula_support_execution_error_engine", L"List entry #$REPLACE_STRING1 ($REPLACE_STRING2) - Runtime Error at position $REPLACE_STRING3:<br/>$REPLACE_STRING4" },
{ L"msgbox_formula_support_execution_error_engine_no_list", L"Formula ($REPLACE_STRING1) - Runtime Error at position $REPLACE_STRING2:<br/>$REPLACE_STRING3" },
{ L"msgbox_formula_support_execution_error_engine_no_pos", L"List entry #$REPLACE_STRING1 ($REPLACE_STRING2) - Runtime Error:<br/>$REPLACE_STRING3" },
{ L"msgbox_formula_support_execution_error_engine_no_list_no_pos", L"Formula ($REPLACE_STRING1) - Runtime Error:<br/>$REPLACE_STRING2" },
{ L"msgbox_recoverable_error_body_taskdialog", L"List entry #$REPLACE_STRING1 ($REPLACE_STRING2) - Runtime Warning at position $REPLACE_STRING3.\n\n$REPLACE_STRING4" },
{ L"msgbox_recoverable_error_body_taskdialog_no_list", L"Formula ($REPLACE_STRING1) - Runtime Warning at position $REPLACE_STRING2.\n\n$REPLACE_STRING3" },
{ L"msgbox_recoverable_error_details_exprtk", L"Expression \"$REPLACE_STRING\" produced an invalid number (NaN or Inf).\n\nNaN: a capture couldn't be parsed as a number, or a string variable was used numerically. Inf: division by zero or overflow.\n\nUse txt(N) for raw text, or guard against invalid values explicitly." },
{ L"msgbox_btn_skip_this_match", L"Skip this match" },
{ L"msgbox_btn_skip_all_errors", L"Skip all errors" },
{ L"msgbox_btn_stop", L"Stop" },
{ L"status_recoverable_errors_skipped_summary", L"$REPLACE_STRING match(es) skipped." },
{ L"msgbox_title_recoverable_errors_skipped_notice", L"Matches Skipped" },
{ L"msgbox_recoverable_errors_skipped_notice", L"$REPLACE_STRING match(es) were skipped because their replacement could not be evaluated.\n\nThe original text was left unchanged for those matches." },
{ L"msgbox_confirm_delete_single", L"Are you sure you want to delete this row?" },
{ L"msgbox_confirm_delete_multiple", L"Are you sure you want to delete $REPLACE_STRING rows?" },
{ L"msgbox_confirm_overwrite_file", L"The file $REPLACE_STRING already exists. Overwrite it?" },
{ L"msgbox_title_clear_list", L"Clear List" },
{ L"msgbox_confirm_clear_list", L"Remove all $REPLACE_STRING entries from the list?<br/><br/>This can be undone with Ctrl+Z." },
{ L"msgbox_unsaved_changes_file", L"You have unsaved changes in the list: '$REPLACE_STRING'.<br/>Save the changes?" },
{ L"msgbox_unsaved_changes_tab",  L"You have unsaved changes in tab '$REPLACE_STRING'.<br/>Would you like to save them?" },
{ L"msgbox_file_modified_prompt", L"'$REPLACE_STRING'<br/><br/>The file has been modified by another program.<br/>Do you want to load the changes and lose unsaved modifications?" },
{ L"msgbox_reload_discard_prompt", L"'$REPLACE_STRING'<br/><br/>This list has unsaved changes.<br/>Reload from disk and lose them?" },
{ L"msgbox_no_files", L"No files matched the specified filter." },
{ L"msgbox_no_docs", L"No open documents matched the specified filter." },
{ L"msgbox_confirm_replace_in_files", L"Do you want to perform replacements in $REPLACE_STRING1 files?<br/><br/>In the directory:<br/>  $REPLACE_STRING2<br/><br/>For file type:<br/>  $REPLACE_STRING3" },
{ L"msgbox_flowtabs_intro_body",
  L"Activating Flow-Tabs (Column Alignment)\n\n"
  L"Please note the following before proceeding:\n\n"
  L"• Tab-delimited files: Existing tabs are reused for alignment.\n"
  L"• Non-tab delimited files: Real Tabs (\\t) are inserted. Note these may affect Find/Replace.\n"
  L"• Notepad++ change history: the margin marks of this document are cleared when the tabs are inserted or removed." },
{ L"msgbox_flowtabs_intro_checkbox", L"Do not show this message again" },
{ L"msgbox_button_ok",     L"OK" },
{ L"msgbox_button_cancel", L"Cancel" },
{ L"msgbox_title_delete_duplicates", L"Delete Duplicates" },
{ L"msgbox_duplicates_question", L"Delete duplicate rows?" },
{ L"msgbox_duplicates_stats", L"Duplicates: $REPLACE_STRING1, groups: $REPLACE_STRING2" },
{ L"msgbox_duplicates_mode", L"Mode: $REPLACE_STRING" },
{ L"msgbox_duplicates_exact", L"Exact Match" },
{ L"msgbox_duplicates_ignoring", L"Ignoring Case" },
{ L"msgbox_duplicates_undo", L"Undo is possible via Ctrl+Z" },
{ L"msgbox_btn_delete_duplicates", L"Delete Duplicates" },
{ L"msgbox_btn_keep_marked", L"Keep Marked" },

// Context Menu List
{ L"ctxmenu_transfer_to_input_fields", L"&Transfer to Input Fields\tAlt+Up" },
{ L"ctxmenu_update_from_input_fields", L"&Update from Input Fields\tAlt+Down" },
{ L"ctxmenu_reset_column_order", L"Reset Column Order" },
{ L"ctxmenu_lock_column_width", L"Lock '$REPLACE_STRING' column width" },
{ L"ctxmenu_search_in_list", L"&Search in List\tCtrl+F" },
{ L"ctxmenu_clear_list", L"&Clear List" },
{ L"ctxmenu_cut", L"Cu&t\tCtrl+X" },
{ L"ctxmenu_copy", L"&Copy\tCtrl+C" },
{ L"ctxmenu_paste", L"&Paste\tCtrl+V" },
{ L"ctxmenu_edit", L"&Edit Field" },
{ L"ctxmenu_delete", L"&Delete\tDel" },
{ L"ctxmenu_select_all", L"Select &All\tCtrl+A" },
{ L"ctxmenu_enable", L"E&nable\tAlt+E" },
{ L"ctxmenu_disable", L"D&isable\tAlt+D" },
{ L"ctxmenu_undo", L"&Undo\tCtrl+Z" },
{ L"ctxmenu_redo", L"&Redo\tCtrl+Y" },
{ L"ctxmenu_add_new_row", L"&Add New Row\tCtrl+I" },
{ L"ctxmenu_set_options", L"Set Options" },
{ L"ctxmenu_clear_options", L"Clear Options" },
{ L"ctxmenu_opt_wholeword", L"Whole Word" },
{ L"ctxmenu_opt_matchcase", L"Match Case" },
{ L"ctxmenu_opt_formula_support", L"Formula Support" },
{ L"ctxmenu_opt_regex", L"Regex" },
{ L"ctxmenu_opt_extended", L"Extended" },

// Context Menu Use-List Button
{ L"ctxmenu_keep_list_visible", L"Keep list always visible" },

// Result Dock Menu
{ L"rdmenu_fold_all",            L"Fold all" },
{ L"rdmenu_unfold_all",          L"Unfold all" },
{ L"rdmenu_collapse_files",      L"Collapse to file list" },
{ L"rdmenu_copy_std",            L"&Copy\tCtrl+C" },
{ L"rdmenu_copy_lines",          L"Copy Selected Line(s)" },
{ L"rdmenu_copy_paths",          L"Copy Selected Pathname(s)" },
{ L"rdmenu_select_all",          L"Select All\tCtrl+A" },
{ L"rdmenu_clear_all",           L"Clear all" },
{ L"rdmenu_open_paths",          L"Open Selected Pathname(s)" },
{ L"rdmenu_wrap",                L"Word wrap long lines" },
{ L"rdmenu_purge",               L"Purge for every search" },

{ L"dock_list_header", L"Search in List ($REPLACE_STRING1 hits in $REPLACE_STRING2 file(s))" },
{ L"dock_single_header", L"Search \"$REPLACE_STRING1\" ($REPLACE_STRING2 hits in $REPLACE_STRING3 file(s))" },
{ L"dock_scan_suffix", L" [$REPLACE_STRING1 file(s) searched$REPLACE_STRING2]" },
{ L"dock_scan_skipped", L", $REPLACE_STRING1 skipped: $REPLACE_STRING2" },
{ L"dock_scan_unreadable_folders", L"; $REPLACE_STRING folder(s) unreadable" },
{ L"dock_docs_scan_suffix", L" [$REPLACE_STRING1 document(s) searched$REPLACE_STRING2]" },
{ L"dock_docs_filtered", L", $REPLACE_STRING1 excluded by filter" },
{ L"dock_skip_binary", L"binary" },
{ L"dock_skip_large", L"too large" },
{ L"dock_skip_unreadable", L"unreadable" },
{ L"dock_skip_undecodable", L"not decodable" },
{ L"dock_skip_readonly", L"read-only" },
{ L"dock_skip_open_unsaved", L"open with unsaved changes" },
{ L"dock_skip_unencodable", L"not encodable" },
{ L"dock_skip_unwritable", L"not writable" },
{ L"dock_crit_header",L"Search \"$REPLACE_STRING1\" ($REPLACE_STRING2 hits)" },
{ L"dock_hits_suffix", L"($REPLACE_STRING hits)" },
{ L"dock_line", L"Line" },

// Configuration Dialog
{ L"config_btn_close", L"Close" },
{ L"config_btn_reset", L"Reset All Settings" },

// Config Categories
{ L"config_cat_search_replace", L"Search and Replace" },
{ L"config_cat_list_view", L"List View and Layout" },
{ L"config_cat_csv", L"CSV Options" },
{ L"config_cat_report", L"Report" },
{ L"config_cat_appearance", L"Appearance" },

// Search & Replace Settings
{ L"config_grp_search_behaviour", L"Search behavior" },
{ L"config_chk_stay_after_replace", L"Replace: Don't move to the following occurrence" },
{ L"config_chk_all_from_cursor", L"Find All, Replace All, Mark: start at cursor" },
{ L"config_chk_mute_sounds", L"Mute all sounds" },
{ L"config_chk_show_formula_errors", L"Show formula error dialogs" },

// File size limit
{ L"config_chk_limit_filesize", L"Skip files larger than" },
{ L"config_chk_skip_binary", L"Skip binary files" },
{ L"config_chk_search_open_docs", L"Use open documents instead of files on disk" },
{ L"config_cat_file_search", L"File Search" },
{ L"config_grp_file_handling", L"File handling" },
{ L"config_lbl_max_filesize_mb", L"MB" },

// Find Input from Selection
{ L"config_grp_find_input", L"Find input from selection" },
{ L"config_chk_pickup_selection", L"Fill Find field with selected text on activation" },
{ L"config_chk_auto_escape_find", L"Auto-escape special characters for active search mode" },

// List View Settings
{ L"config_grp_list_behavior", L"List Behavior" },
{ L"config_chk_doubleclick", L"Edit in-place on double-click" },
{ L"config_chk_hover_text", L"Show full text on hover" },
{ L"config_chk_highlight_match", L"Select list entry on Find Next/Prev" },
{ L"config_chk_keep_list_visible", L"Keep list always visible" },
{ L"config_chk_new_entries_at_top", L"Add new entries at the top" },
{ L"config_chk_scroll_new_entries", L"Scroll to new entries" },
{ L"config_lbl_edit_height", L"Expanded edit height (lines):" },
{ L"config_grp_result_dock", L"Result Dock" },
{ L"config_chk_group_results", L"Find All: Group hits by list entry" },
{ L"config_chk_result_dock_entry_colors", L"Use list colors in search results" },

// CSV Settings
{ L"config_grp_csv_settings", L"CSV Settings" },
{ L"config_chk_numeric_align", L"Flow Tabs: Right-align numeric columns" },
{ L"config_chk_flowtabs_intro_dontshow", L"Flow Tabs: Don't show intro message" },
{ L"config_chk_duplicate_bookmarks", L"Mark duplicate rows with bookmarks" },
{ L"config_lbl_csv_sort", L"Header rows (Sort, Find Duplicates):" },

// Export
{ L"config_grp_report", L"Copy Report" },
{ L"config_lbl_report_template", L"Template:" },
{ L"config_chk_report_header", L"Add header row" },
{ L"ctxmenu_copy_report", L"Copy Report" },
{ L"status_report_copied", L"Copied report of $REPLACE_STRING entries to clipboard." },
{ L"status_no_items_to_report", L"No items to report." },
{ L"status_list_already_open", L"List already open: switched to existing tab." },

// Appearance Settings
{ L"config_grp_interface", L"Interface" },
{ L"config_lbl_foreground", L"Foreground transparency" },
{ L"config_lbl_background", L"Background transparency" },
{ L"config_lbl_scale_factor", L"Scale factor" },
{ L"config_chk_enable_tooltips", L"Enable tooltips" },
{ L"config_grp_editor_marking", L"Editor Marking" },
{ L"config_chk_use_list_colors_marking", L"Use list colors for text marking" },

// Plugin Menu
{ L"menu_open", L"&MultiReplace..." },
{ L"menu_settings", L"&Settings..." },
{ L"menu_documentation", L"&Documentation" },
{ L"menu_tandem_mode", L"&Tandem Mode" },
{ L"menu_reopen_on_startup", L"&Reopen on Startup" },
{ L"menu_about", L"&About" },

// Plugin Commands (assignable via Settings > Shortcut Mapper > Plugin Commands)
{ L"cmd_focus_results", L"Focus Search Results" },
{ L"cmd_next_result", L"Next Search Result" },
{ L"cmd_prev_result", L"Previous Search Result" },
{ L"cmd_mark_replacements", L"Mark Replacements" },
{ L"cmd_next_replacement", L"Next Replacement" },
{ L"cmd_prev_replacement", L"Previous Replacement" },
{ L"cmd_revert_replacement", L"Revert Replacement" },
{ L"cmd_goto_list_entry", L"Go to List Entry" },

// About Dialog
{ L"about_title", L"MultiReplace Plugin" },
{ L"about_version", L"Version:" },
{ L"about_author", L"Author:" },
{ L"about_license", L"License:" },
{ L"about_help_support", L"Help and Support" },
{ L"about_ok", L"OK" },

// Debug Window
{ L"debug_title", L"Debug Information" },
{ L"debug_title_complete", L"Debug Information (Complete)" },
{ L"debug_btn_next", L"Next" },
{ L"debug_btn_stop", L"Stop" },
{ L"debug_btn_close", L"Close" },
{ L"debug_btn_copy", L"Copy" },
{ L"debug_btn_run_to_end", L"Run to End" },
{ L"debug_col_variable", L"Variable" },
{ L"debug_col_type", L"Type" },
{ L"debug_col_value", L"Value" },

// Tab bar (multi-tab lists)
{ L"tab_menu_rename",              L"Rename" },
{ L"tab_menu_duplicate",           L"Duplicate" },
{ L"tab_menu_save",                L"Save" },
{ L"tab_menu_save_as",             L"Save As..." },
{ L"tab_menu_save_a_copy",         L"Save a Copy..." },
{ L"tab_menu_reload",              L"Reload" },
{ L"tab_menu_open_file_location",  L"Open File Location" },
{ L"tab_menu_close",               L"Close" },
{ L"tab_menu_close_multiple",      L"Close Multiple Tabs" },
{ L"tab_menu_close_others",        L"Close All BUT This" },
{ L"tab_menu_close_all",           L"Close All" },
{ L"tab_menu_apply_layout_to_all", L"Apply Column Layout to All Tabs" },
{ L"tab_menu_replace_all_one_pass", L"Replace All in One Pass" },

{ L"msgbox_title_one_pass_intro", L"Replace All in One Pass" },
{ L"msgbox_one_pass_intro_body",
    L"On:\n"
    L"The text is walked once. Replacements happen during that single "
    L"sweep, and replaced text is never touched again.\n\n"
    L"Off:\n"
    L"Each list entry is applied to the whole text in sequence. Text "
    L"produced by one entry can be changed again by a later one.\n\n"
    L"Example with cat -> dog and dog -> cat:\n"
    L"On:  cat dog -> dog cat\n"
    L"Off: cat dog -> cat cat" },
{ L"tab_duplicate_suffix",         L"(copy)" },
{ L"tab_untitled",                 L"Untitled" },

};

const size_t ENGLISH_PAIRS_COUNT = sizeof(ENGLISH_PAIRS) / sizeof(ENGLISH_PAIRS[0]);

// ============================================================
// Main Panel: Control Text Mappings
// ============================================================

const UITextMapping CONTROL_TEXT_MAPPINGS[] = {
    // Labels
    { IDC_STATIC_FIND,                 L"panel_find_what" },
    { IDC_STATIC_REPLACE,              L"panel_replace_with" },
    // Checkboxes
    { IDC_WHOLE_WORD_CHECKBOX,         L"panel_match_whole_word_only" },
    { IDC_MATCH_CASE_CHECKBOX,         L"panel_match_case" },
    { IDC_FORMULA_SUPPORT_CHECKBOX,      L"panel_formula_support" },
    { IDC_FORMULA_SUPPORT_HELP,          L"panel_help" },
    { IDC_WRAP_AROUND_CHECKBOX,        L"panel_wrap_around" },
    { IDC_REPLACE_AT_MATCHES_CHECKBOX, L"panel_replace_at_matches" },
    // Group boxes
    { IDC_SEARCH_MODE_GROUP,           L"panel_search_mode" },
    { IDC_SCOPE_GROUP,                 L"panel_scope" },
    // Radio buttons
    { IDC_NORMAL_RADIO,                L"panel_normal" },
    { IDC_EXTENDED_RADIO,              L"panel_extended" },
    { IDC_REGEX_RADIO,                 L"panel_regular_expression" },
    { IDC_ALL_TEXT_RADIO,              L"panel_all_text" },
    { IDC_SELECTION_RADIO,             L"panel_selection" },
    { IDC_COLUMN_MODE_RADIO,           L"panel_csv" },
    // Column mode labels
    { IDC_COLUMN_NUM_STATIC,           L"panel_cols" },
    { IDC_DELIMITER_STATIC,            L"panel_delim" },
    { IDC_QUOTECHAR_STATIC,            L"panel_quote" },
    // Buttons
    { IDC_COPY_TO_LIST_BUTTON,         L"panel_add_into_list" },
    { IDC_REPLACE_ALL_BUTTON,          L"panel_replace_all" },
    { IDC_REPLACE_BUTTON,              L"panel_replace" },
    { IDC_FIND_ALL_BUTTON,             L"panel_find_all" },
    { IDC_FIND_NEXT_BUTTON,            L"panel_find_next" },
    { IDC_MARK_BUTTON,                 L"panel_mark_matches" },
    { IDC_MARK_MATCHES_BUTTON,         L"panel_mark_matches_small" },
    { IDC_CLEAR_MARKS_BUTTON,          L"panel_clear_all_marks" },
    { IDC_LOAD_FROM_CSV_BUTTON,        L"panel_load_list" },
    { IDC_LOAD_LIST_BUTTON,            L"panel_load_list" },
    { IDC_SAVE_TO_CSV_BUTTON,          L"panel_save_list" },
    { IDC_SAVE_AS_BUTTON,              L"panel_save_as" },
    // Replace in Files panel
    { IDC_DIR_STATIC,                  L"panel_directory" },
    { IDC_FILTER_STATIC,               L"panel_filter" },
    { IDC_SUBFOLDERS_CHECKBOX,         L"panel_in_subfolders" },
    { IDC_HIDDENFILES_CHECKBOX,        L"panel_in_hidden_folders" },
    { IDC_ALL_DOCS_CHECKBOX,           L"panel_all_documents" },
    { IDC_TAB_COLOR_STATIC,            L"panel_tab_color" },
    { IDC_CANCEL_REPLACE_BUTTON,       L"panel_cancel_replace" },
};

const size_t CONTROL_TEXT_MAPPINGS_COUNT = sizeof(CONTROL_TEXT_MAPPINGS) / sizeof(CONTROL_TEXT_MAPPINGS[0]);

// ============================================================
// Main Panel: Tooltip Mappings (for future use when tooltips are centralized)
// ============================================================

const UITooltipMapping TOOLTIP_MAPPINGS[] = {
    { IDC_COLUMN_NUM_EDIT,             L"tooltip_columns" },
    { IDC_DELIMITER_EDIT,              L"tooltip_delimiter" },
    { IDC_QUOTECHAR_EDIT,              L"tooltip_quote" },
    { IDC_REPLACE_HIT_EDIT,            L"tooltip_replace_at_matches" },
    { IDC_COLUMN_SORT_ASC_BUTTON,      L"tooltip_sort_ascending" },
    { IDC_COLUMN_SORT_DESC_BUTTON,     L"tooltip_sort_descending" },
    { IDC_COLUMN_DROP_BUTTON,          L"tooltip_drop_columns" },
    { IDC_COLUMN_COPY_BUTTON,          L"tooltip_copy_columns" },
    { IDC_COLUMN_HIGHLIGHT_BUTTON,     L"tooltip_column_highlight" },
    { IDC_COLUMN_GRIDTABS_BUTTON,      L"tooltip_column_tabs" },
    { IDC_COPY_MARKED_TEXT_BUTTON,     L"tooltip_copy_marked_text" },
    { IDC_REPLACE_ALL_SMALL_BUTTON,    L"tooltip_replace_all" },
    { IDC_2_BUTTONS_MODE,              L"tooltip_2_buttons_mode" },
    { IDC_SAVE_BUTTON,                 L"tooltip_save" },
};

const size_t TOOLTIP_MAPPINGS_COUNT = sizeof(TOOLTIP_MAPPINGS) / sizeof(TOOLTIP_MAPPINGS[0]);

// ============================================================
// ListView Header Text Mappings
// ============================================================

const UIHeaderMapping HEADER_TEXT_MAPPINGS[] = {
    { ColumnID::FindCount,    L"header_find_count" },
    { ColumnID::ReplaceCount, L"header_replace_count" },
    { ColumnID::Find,     L"header_find" },
    { ColumnID::Replace,  L"header_replace" },
    { ColumnID::WholeWord,    L"header_whole_word" },
    { ColumnID::MatchCase,    L"header_match_case" },
    { ColumnID::FormulaSupport, L"header_formula_support" },
    { ColumnID::Extended,      L"header_extended" },
    { ColumnID::Regex,         L"header_regex" },
    { ColumnID::Comments,      L"header_comments" },
    { ColumnID::LastModified, L"header_timestamp" },
};

const size_t HEADER_TEXT_MAPPINGS_COUNT = sizeof(HEADER_TEXT_MAPPINGS) / sizeof(HEADER_TEXT_MAPPINGS[0]);

// ============================================================
// ListView Header Tooltip Mappings
// ============================================================

const UIHeaderMapping HEADER_TOOLTIP_MAPPINGS[] = {
    { ColumnID::WholeWord,    L"tooltip_header_whole_word" },
    { ColumnID::MatchCase,    L"tooltip_header_match_case" },
    { ColumnID::FormulaSupport, L"tooltip_header_formula_support" },
    { ColumnID::Extended,      L"tooltip_header_extended" },
    { ColumnID::Regex,         L"tooltip_header_regex" },
};

const size_t HEADER_TOOLTIP_MAPPINGS_COUNT = sizeof(HEADER_TOOLTIP_MAPPINGS) / sizeof(HEADER_TOOLTIP_MAPPINGS[0]);