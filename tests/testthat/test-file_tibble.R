# The one-pass listing has to give what list.files() and file.info() give.

make_folder <- function() {
  folder <- tempfile("file tibble ")
  dir.create(file.path(folder, "B 1", "École d'été"), recursive = TRUE)
  dir.create(file.path(folder, "empty"))
  dir.create(file.path(folder, ".hidden"))
  writeLines("a", file.path(folder, "top.xlsx"))
  writeLines("abc", file.path(folder, "B 1", "a, b.XLSX"))
  writeLines("abcd", file.path(folder, "B 1", "~$a, b.xlsx"))
  writeLines("abcde", file.path(folder, "B 1", "École d'été", "plan.pdf"))
  writeLines("x", file.path(folder, ".hidden", "no.xlsx"))
  Sys.setFileTime(file.path(folder, "top.xlsx"), as.POSIXct("2026-07-01 12:34:56"))
  folder
}

simple <- function(x) {
  x <- tidyr::unnest(x, metadata)
  x <- x[order(x$file), c("file", "path", "size", "isdir", "mtime")]
  # The size of a folder means nothing and differs between systems.
  x$size[x$isdir] <- 0
  x$path <- as.character(x$path)
  x
}

test_that("include_dirs adds the folders, empty ones too, and changes nothing else", {
  folder <- make_folder()
  files <- simple(file_tibble(folder, recursive = TRUE, filter_out_tilda = FALSE))
  both <- simple(file_tibble(folder, file_type = "xlsx", recursive = TRUE, include_dirs = TRUE))

  expect_equal(nrow(files), 4)
  expect_false(any(files$isdir))
  expect_setequal(both$file[both$isdir], c("B 1", "B 1/École d'été", "empty"))
  expect_setequal(both$file[!both$isdir], c("top.xlsx", "B 1/a, b.XLSX"))
})

test_that("the one-pass listing matches list.files() and file.info()", {
  powershell <- if (.Platform$OS.type == "windows") "powershell" else "pwsh"
  skip_if(Sys.which(powershell) == "", "PowerShell is not installed")
  folder <- make_folder()

  listed <- list_folder_one_pass(folder, recursive = TRUE, powershell = powershell)
  listed <- listed[order(listed$file), ]
  usual <- simple(file_tibble(folder, recursive = TRUE, filter_out_tilda = FALSE, include_dirs = TRUE))

  expect_equal(listed$file, usual$file)
  expect_equal(listed$isdir, usual$isdir)
  expect_equal(listed$size, usual$size)
  expect_equal(as.numeric(listed$mtime), as.numeric(usual$mtime), tolerance = 1e-9)

  top <- list_folder_one_pass(folder, recursive = FALSE, powershell = powershell)
  expect_setequal(top$file, list.files(folder))

  empty <- list_folder_one_pass(file.path(folder, "empty"), powershell = powershell)
  expect_equal(nrow(empty), 0)
  expect_error(list_folder_one_pass(file.path(folder, "nowhere"), powershell = powershell), "could not list")
})

test_that("one_pass = TRUE gives the same tibble as the usual way", {
  folder <- make_folder()
  for (include_dirs in c(TRUE, FALSE)) {
    for (recursive in c(TRUE, FALSE)) {
      usual <- file_tibble(folder, file_type = "xlsx", recursive = recursive, include_dirs = include_dirs)
      fast <- file_tibble(folder, file_type = "xlsx", recursive = recursive, include_dirs = include_dirs,
                          one_pass = TRUE)
      expect_equal(simple(fast), simple(usual), tolerance = 1e-9)
    }
  }
})
