#' List a Folder in One Pass, Through PowerShell
#'
#' Windows sends the name, size and modified time of everything in a folder in
#' one reply. \code{list.files()} keeps only the names, so \code{file.info()} has
#' to ask for the rest file by file, which takes minutes on a slow network
#' drive. PowerShell's \code{Get-ChildItem} keeps what came in the first reply.
#'
#' @param folder_path Character. The folder to list.
#' @param recursive Logical. Should subdirectories be listed too?
#' @param powershell Character. The PowerShell program to run.
#'
#' @return A tibble of files and folders with columns file (relative to
#' \code{folder_path}), size, isdir and mtime. It stops if PowerShell can't be
#' run or couldn't read part of the folder, so a partial list is never returned.
#' @importFrom dplyr filter mutate arrange transmute
#' @importFrom readr read_csv cols col_character
#' @importFrom stringr str_detect str_replace_all
#' @keywords internal
list_folder_one_pass <- function(folder_path, recursive = FALSE, powershell = "powershell") {
  listing <- tempfile(fileext = ".csv")
  on.exit(unlink(listing))

  # The paths go in as environment variables, so that an accent, an apostrophe
  # or a space in one can't break the command. -Force includes hidden files,
  # which list.files() also lists. A folder's Length is not its size.
  command <- paste0(
    "$ErrorActionPreference = 'Stop'; ",
    "$root = (Get-Item -LiteralPath $env:XLR8_FOLDER -Force).FullName.TrimEnd('\\', '/'); ",
    "Get-ChildItem -LiteralPath $env:XLR8_FOLDER -Force ", if (recursive) "-Recurse ",
    "| Select-Object @{n='file'; e={$_.FullName.Substring($root.Length + 1)}}, ",
    "@{n='size'; e={if ($_.PSIsContainer) {0} else {$_.Length}}}, ",
    "@{n='isdir'; e={$_.PSIsContainer}}, ",
    "@{n='ticks'; e={$_.LastWriteTimeUtc.Ticks}} ",
    "| Export-Csv -LiteralPath $env:XLR8_LISTING -NoTypeInformation -Encoding UTF8"
  )

  Sys.setenv(XLR8_FOLDER = folder_path, XLR8_LISTING = listing)
  on.exit(Sys.unsetenv(c("XLR8_FOLDER", "XLR8_LISTING")), add = TRUE)
  quoting <- if (.Platform$OS.type == "windows") "cmd" else "sh"
  output <- suppressWarnings(
    system2(powershell, c("-NoProfile", "-NonInteractive", "-Command", shQuote(command, quoting)),
            stdout = TRUE, stderr = TRUE)
  )
  status <- attr(output, "status")
  if (!is.null(status) && status != 0) {
    stop("PowerShell could not list ", folder_path, ": ", paste(output, collapse = " "), call. = FALSE)
  }

  # An empty folder gives no file, or one with nothing in it.
  if (!file.exists(listing) || file.size(listing) < 10) {
    return(tibble(file = character(), size = numeric(), isdir = logical(),
                  mtime = as.POSIXct(numeric(), origin = "1970-01-01")))
  }

  read_csv(listing, col_types = cols(.default = col_character()), na = character(), trim_ws = FALSE) |>
    transmute(
      file  = str_replace_all(file, "\\\\", "/"),
      size  = as.numeric(size),
      isdir = isdir == "True",
      # Ticks are ten-millionths of a second since the year 1.
      mtime = as.POSIXct(as.numeric(ticks) / 1e7 - 62135596800, origin = "1970-01-01")
    ) |>
    # list.files() leaves out anything that starts with a full stop.
    filter(!str_detect(file, "(^|/)\\.")) |>
    arrange(file)
}

#' Retrieve File Information for a Single Path
#'
#' This function returns a tibble with details about files in a given folder path.
#'
#' @param folder_path Character. The path of the folder from which files' information is to be extracted.
#' @param file_type Character. Type or extension of the files to be considered. Default is "." (all files).
#' @param recursive Logical. Should files from subdirectories also be included? Default is FALSE.
#' @param filter_out_tilda Logical. Should files with names containing a tilde (~) be excluded? Default is TRUE.
#' @param include_dirs Logical. With \code{recursive = TRUE}, should the folders be listed too, empty ones
#' included? They have \code{isdir} TRUE, and \code{file_type} doesn't apply to them. Default is FALSE.
#' @param one_pass Logical. On Windows, get everything in one pass through PowerShell. This is much faster
#' for a big folder on a slow network drive, and slower for a small one, because starting PowerShell takes
#' about a second per folder path. If it fails, the usual way is used, with a warning. It has no effect on
#' other systems. Default is FALSE.
#'
#' @return A tibble containing columns: file (name of the file), path (complete path of the file),
#' size (file size), isdir (is it a directory?), and mtime (last modification time).
#'
#' @importFrom fs path
#' @importFrom stringr str_detect str_c str_sub regex
#' @importFrom tibble tibble as_tibble
#' @importFrom dplyr select filter mutate
#' @importFrom gplyr filter_in_str
#' @examples
#' \dontrun{
#' file_tibble_single_path(folder_path = "./my_directory")
#' }
#' @keywords internal
file_tibble_single_path <- function (folder_path,
                                     file_type = ".",
                                     recursive = FALSE,
                                     filter_out_tilda = TRUE,
                                     include_dirs = FALSE,
                                     one_pass = FALSE) {

  if (str_sub(folder_path, start = -1L) != "/") {
    folder_path <- str_c(folder_path, "/")
  }

  listing <- NULL
  if (one_pass && .Platform$OS.type == "windows") {
    listing <- tryCatch(
      list_folder_one_pass(folder_path, recursive),
      error = function(e) {
        warning(conditionMessage(e), " Listing it the usual way.", call. = FALSE)
        NULL
      }
    )
    # Without recursive, list.files() gives the folders as well, so they stay.
    if (!is.null(listing) && recursive && !include_dirs) listing <- filter(listing, !isdir)
  }

  add_details <- function(df) {
    mutate(
      df,
      path = path(folder_path, file),
      file.info(path, extra_cols = FALSE) |>
        as_tibble() |>
        select(size, isdir, mtime)
    )
  }

  if (is.null(listing) && include_dirs) {
    # What is a folder isn't known until its details are, so they come first.
    listing <- tibble(file = list.files(folder_path, recursive = recursive, include.dirs = TRUE)) |>
      add_details()
  }

  if (is.null(listing)) {
    # Filter on file names first, then look up file details in one vectorized call.
    # Calling file.info() once per file is very slow in large folders.
    return(
      tibble(file = list.files(folder_path, recursive = recursive)) |>
        filter_in_str(file, str_c(file_type, "$")) |>
        filter(!(filter_out_tilda & str_detect(file, "~"))) |>
        add_details()
    )
  }

  listing |>
    filter((include_dirs & isdir %in% TRUE) |
             str_detect(file, regex(str_c(file_type, "$"), ignore_case = TRUE))) |>
    filter(!(filter_out_tilda & str_detect(file, "~"))) |>
    mutate(path = path(folder_path, file)) |>
    select(file, path, size, isdir, mtime)
}


#' Re-Nest Metadata
#'
#' This function aggregates file information from multiple folder paths into a single tibble.
#'
#' @param df A dataframe containing columns to be contained within the metadata column.
#'
#' @return A tibble with a nested metadata column.
#'
#' @importFrom tidyr nest
#' @importFrom dplyr any_of
#' @export
nest_metadata <- function (df) {
  metadata_columns <- c(
    "folder_paths",
    "file_type",
    "recursive",
    "filter_out_tilda",
    "size",
    "isdir",
    "mtime",
    "update_needed_raw",
    "update_needed_form",
    "form_name_version",
    "sheets",
    "sheets_regex"
  )

  nest(df, metadata = any_of(metadata_columns))
}

#' Retrieve File Information for Multiple Paths
#'
#' This function aggregates file information from multiple folder paths into a single tibble.
#'
#' @param folder_paths Character vector. Paths of the folders from which files' information is to be extracted.
#' @param file_type Character. Type or extension of the files to be considered. Default is "." (all files).
#' @param recursive Logical. Should files from subdirectories also be included? Default is FALSE.
#' @param filter_out_tilda Logical. Should files with names containing a tilde (~) be excluded? Default is TRUE.
#' @param include_dirs Logical. With \code{recursive = TRUE}, should the folders be listed too, empty ones
#' included? They have \code{isdir} TRUE, and \code{file_type} doesn't apply to them. Default is FALSE.
#' @param one_pass Logical. On Windows, get everything in one pass through PowerShell. This is much faster
#' for a big folder on a slow network drive, and slower for a small one, because starting PowerShell takes
#' about a second per folder path. If it fails, the usual way is used, with a warning. It has no effect on
#' other systems. Default is FALSE.
#'
#' @return A tibble with one row per unique file-path combination, with columns: folder_paths (list of all folder paths provided),
#' file_type (type of the file considered), recursive (were subdirectories included?), filter_out_tilda (were files with tildes excluded?),
#' file (name of the file), path (complete path of the file), and metadata (a list column containing details like size, isdir, and mtime).
#'
#' @importFrom purrr map
#' @importFrom dplyr bind_rows mutate
#' @export
file_tibble <- function (folder_paths,
                         file_type = ".",
                         recursive = FALSE,
                         filter_out_tilda = TRUE,
                         include_dirs = FALSE,
                         one_pass = FALSE) {

  bind_rows(
    map(folder_paths,
        file_tibble_single_path,
        file_type = file_type,
        recursive = recursive,
        filter_out_tilda = filter_out_tilda,
        include_dirs = include_dirs,
        one_pass = one_pass)
  ) |>
    mutate(
      folder_paths = list(folder_paths),
      file_type = file_type,
      recursive = recursive,
      filter_out_tilda = filter_out_tilda,
      update_needed_raw = TRUE,
      update_needed_form = TRUE,
      .before = 1
    ) |>
    nest_metadata()
}





#' Read and Extract Structured Data from Excel Files in a Folder
#'
#' Scans a folder for `.xlsx` files, reads them using `read_excel_all()`,
#' extracts the form version from each file, retrieves corresponding metadata
#' from the `form_metadata` database table, and optionally extracts structured data
#' using `xlr8_read()`.
#'
#' @param path Character. Folder path to search for Excel files.
#' @param recursive Logical. Whether to search subdirectories recursively. Default is `FALSE`.
#' @param filter_out_tilda Logical. Whether to exclude files with a tilde (`~`) in the name. Default is `TRUE`.
#' @param sheets Optional character vector specifying exact sheet names to read. Passed to `read_excel_all()`.
#' @param sheet_regex Regular expression to match sheet names if `sheets` is `NULL`. Default is `"."`.
#' @param extract Logical. Whether to extract structured data using `xlr8_read()`. If `FALSE`, only metadata is attached.
#'
#' @return A tibble where each row represents a processed Excel file. Columns include:
#' \describe{
#'   \item{file}{File name.}
#'   \item{path}{Full file path.}
#'   \item{raw_df}{Raw data read from the Excel file (nested).}
#'   \item{form_name}{Form name extracted from the hidden "form" sheet.}
#'   \item{form_metadata}{Metadata tibble for the form (nested), if found in the database.}
#'   \item{...}{If `extract = TRUE`, additional columns for each variable/table defined in the form metadata. Tables are nested tibbles.}
#' }
#'
#' @details
#' - Excel files must include a hidden sheet named `"form"` with a version string (e.g., `"my_form_v0001"`) in cell A1.
#' - Metadata must be stored in a database table named `"form_metadata"` (populated via `summarize_metadata()`).
#' - Progress bars are shown if `.progress` is used (requires `purrr >= 1.0.0`).
#'
#' @importFrom purrr map map_chr map2
#' @importFrom dplyr mutate select left_join distinct
#' @importFrom tidyr unnest
#' @importFrom tibble tibble
#' @export
xlr8_read_folder <- function (path,
                              recursive = FALSE,
                              filter_out_tilda = TRUE,
                              sheets = NULL,
                              sheet_regex = ".",
                              extract = TRUE) {
  out <- file_tibble(
    path,
    file_type = "xlsx",
    recursive = recursive,
    filter_out_tilda = filter_out_tilda
  ) %>%
    mutate(
      raw_df = map(path, read_excel_all, sheets, sheet_regex),
      form_name = map_chr(raw_df, extract_form_name, .progress = "Reading in Raw Files")
    )

  if (extract) {
    #An interim step is needed here so we don't query the database unnecessarily.
    metadata_forms <- out %>%
      select(form_name) %>%
      unique() %>%
      mutate(form_metadata = map(
        form_name,
        ~ ezql_table("form_metadata") %>% filter(form == .x)
      ))

    out <- out %>%
      left_join(metadata_forms) %>%
      mutate(data = map2(raw_df, form_metadata, xlr8_read, .progress = "Extracting Data")) %>%
      unnest(data)
  }
  return(out)

  #Just as an FYI these are the columns nested within the metadata.

  # metadata_columns <- c(
  #   "folder_paths",
  #   "file_type",
  #   "recursive",
  #   "filter_out_tilda",
  #   "size",
  #   "isdir",
  #   "mtime",
  #   "update_needed_raw",
  #   "update_needed_form",
  #   "form_name_version",
  #   "sheets",
  #   "sheets_regex"
  # )

}
