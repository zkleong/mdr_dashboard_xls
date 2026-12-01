# Make a synthetic test dataset (CSV files) to paste into the dashboard.
#
#   Rscript tools/make_test_data.R            # writes to test-data/
#   Rscript tools/make_test_data.R some/dir   # writes there instead
#
# Or open this file in RStudio and click Source. Base R only: no packages.
#
# Writes four files (test-data/ is git-ignored, so they are never committed):
#
#   isolates.csv     paste rows 2+ into the Isolates sheet at A2 (columns A:J)
#   inpatients.csv   paste column B into Inpatients B2 (Jan 2025 to Dec 2026,
#                    the same rows as the sheet)
#   expected.csv     what Incidence and Prevalence should show for 2025 and
#                    2026, counting "By species", plus a few check cells
#   planted.csv      the edge cases planted in the isolates, with their
#                    Isolates row number and what should happen
#
# Everything is made up: names are "Test Patient nnn" and RNs are "SB" plus
# four digits, too short to look like a real RN to tools/check_no_data.py.
# Dates are written as yyyy-mm-dd, which Excel reads as dates in any locale.
#
# The expected counts follow the dashboard's rules (Notes sheet and
# docs/build.md): a key is RN + source + organism + group, and a key counts
# in the month it first appears but not again in the month after.

args <- commandArgs(trailingOnly = TRUE)
out <- if (length(args)) args[[1]] else "test-data"
dir.create(out, showWarnings = FALSE, recursive = TRUE)
set.seed(2025)

GROUPS <- c("ACINETOBACTER", "CRE", "MRSA", "KLEBSIELLA", "E.COLI",
            "PSEUDOMONAS", "VRE")
YEARS <- c(2025, 2026)
LAST <- as.Date("2026-11-30")                # data up to the end of Nov 2026
HEADERS <- c("name", "id", "date_admit", "date_specimen", "diagnosis",
             "date_report", "ward", "source", "organism", "status")

# Starter lists, as in workbook/lists-starter.xlsx. Keep the two in step.
SOURCES <- c("Blood C&S", "Urine C&S", "Tracheal aspirate (TAS)", "BAL",
             "Sputum", "Rectal swab", "Nasal swab", "Pus C&S", "Tissue C&S",
             "Wound swab", "CSF C&S", "Pleural fluid", "Other swab")
MAP <- c("MRAB (Acinetobacter baumannii)" = "ACINETOBACTER",
         "CRE - Klebsiella pneumoniae"    = "CRE",
         "CRE - E. coli"                  = "CRE",
         "CRE - Enterobacter hormaechei"  = "CRE",
         "CRE - Enterobacter kobei"       = "CRE",
         "CRE - other Enterobacterales"   = "CRE",
         "MRSA"                           = "MRSA",
         "ESBL - Klebsiella pneumoniae"   = "KLEBSIELLA",
         "ESBL - E. coli"                 = "E.COLI",
         "MRO Pseudomonas aeruginosa"     = "PSEUDOMONAS",
         "VRE"                            = "VRE",
         "Other MDRO (write in status)"   = "OTHER")
WARDS <- c("Ward A", "Ward B")
STATUSES <- c("Infection", "Coloniser")
DIAGNOSES <- c("Sepsis", "Pneumonia", "VAP", "CLABSI", "UTI", "Post-op",
               "Trauma", "Burns", "Screening")
CHARTED <- names(MAP)[MAP %in% GROUPS]
# Screening and respiratory specimens are the most common.
SRC_W <- setNames(rep(1, length(SOURCES)), SOURCES)
SRC_W[c("Rectal swab", "Tracheal aspirate (TAS)", "Nasal swab", "Blood C&S",
        "Urine C&S", "BAL", "Sputum")] <- c(5, 4, 3, 3, 2, 2, 2)

# Isolates are collected in a list of one-row data frames; dates are kept as
# text ("" for blank) so a planted text date can sit beside real ones.
rows <- list()
planted <- list()
pick <- function(x, ...) x[sample.int(length(x), 1, ...)]
fmt <- function(d) if (inherits(d, "Date")) format(d, "%Y-%m-%d") else ""

add <- function(name, id, admit, spec, src, org, ward = NULL, status = NULL,
                diag = NULL) {
  report <- if (inherits(spec, "Date")) spec + sample(1:4, 1) else NA
  r <- data.frame(name = name, id = id, date_admit = fmt(admit),
                  date_specimen = fmt(spec),
                  diagnosis = if (is.null(diag)) pick(DIAGNOSES) else diag,
                  date_report = fmt(report),
                  ward = if (is.null(ward)) pick(WARDS) else ward,
                  source = src, organism = org,
                  status = if (is.null(status)) pick(STATUSES) else status,
                  stringsAsFactors = FALSE)
  rows[[length(rows) + 1]] <<- r
  length(rows)                               # index, to mark planted rows
}
plant <- function(what, expect, idx) {
  for (i in idx) planted[[length(planted) + 1]] <<- list(i = i, what = what, expect = expect)
}
rn <- function(n, style = 1) c(sprintf("SB %04d", n), sprintf("SB%04d", n), sprintf("sb %04d", n))[style]

# --- background: patients with one or more MDROs during a ward stay ---------
pid <- 0
for (day in as.list(seq(as.Date("2025-01-01"), LAST, by = "day"))) {
  for (k in seq_len(pick(c(0, 0, 0, 1)))) {   # about 7-8 new MDRO patients a month
    pid <- pid + 1
    name <- sprintf("Test Patient %03d", pid); id <- pid + 1000
    admit <- day - sample(0:5, 1)
    stay <- sample(4:45, 1)
    orgs <- sample(CHARTED, pick(c(1, 1, 1, 2)))
    if (runif(1) < 0.04) orgs <- c(orgs, "Other MDRO (write in status)")
    style <- pick(c(1, 1, 1, 2, 3))           # one way of typing the RN per patient
    for (org in orgs) {
      src <- sample(SOURCES, 1, prob = SRC_W)
      first <- admit + sample(1:max(1, stay %/% 3), 1)
      for (j in seq_len(pick(c(1, 1, 2, 3))) - 1) {   # repeat specimens
        d <- first + j * sample(5:20, 1)
        if (d > LAST || d > admit + stay) break
        add(name, rn(id, style), admit, d, src, org)
      }
    }
  }
}

# --- planted edge cases ---------------------------------------------------------
D <- as.Date
P <- function(n) list(name = sprintf("Test Patient %d", n), id = rn(n))
p <- P(9001)
plant("Dec 2025 isolate repeated in Jan 2026 (same RN, source, organism)",
      "counts in Dec 2025; not new in Jan 2026",
      c(add(p$name, p$id, D("2025-12-01"), D("2025-12-12"), "BAL", "MRSA"),
        add(p$name, p$id, D("2025-12-01"), D("2026-01-08"), "BAL", "MRSA")))
p <- P(9002)
plant("Same isolate in Mar, gap in Apr, again in May 2026",
      "counts in Mar and again in May (only the month before is checked)",
      c(add(p$name, p$id, D("2026-03-01"), D("2026-03-05"), "Rectal swab", "VRE"),
        add(p$name, p$id, D("2026-03-01"), D("2026-05-06"), "Rectal swab", "VRE")))
p <- P(9003)
plant("Two CRE species from one specimen",
      "By species: 2 CRE in Apr 2026; By case (Notes G6): 1",
      c(add(p$name, p$id, D("2026-04-01"), D("2026-04-09"), "Tracheal aspirate (TAS)", "CRE - Klebsiella pneumoniae"),
        add(p$name, p$id, D("2026-04-01"), D("2026-04-09"), "Tracheal aspirate (TAS)", "CRE - E. coli")))
p <- P(9004)
plant("Exact double entry", "yellow in Isolates; counts once (1 E.COLI, Jun 2026)",
      c(add(p$name, p$id, D("2026-06-02"), D("2026-06-10"), "Urine C&S", "ESBL - E. coli", status = "Infection", diag = "UTI"),
        add(p$name, p$id, D("2026-06-02"), D("2026-06-10"), "Urine C&S", "ESBL - E. coli", status = "Infection", diag = "UTI")))
nm <- "Test Patient 9005"
plant("One RN typed three ways, source with stray case and space",
      "one patient, one key: 1 KLEBSIELLA in Jul 2026",
      c(add(nm, "SB 9005", D("2026-07-01"), D("2026-07-03"), "Sputum", "ESBL - Klebsiella pneumoniae"),
        add(nm, "SB9005", D("2026-07-01"), D("2026-07-12"), "sputum ", "ESBL - Klebsiella pneumoniae"),
        add(nm, "sb 9005", D("2026-07-01"), D("2026-07-20"), "SPUTUM", "ESBL - Klebsiella pneumoniae")))
p <- P(9006)
plant("Same patient and organism, two different sources",
      "2 MRSA in Aug 2026 (each source is its own incidence)",
      c(add(p$name, p$id, D("2026-08-01"), D("2026-08-04"), "Nasal swab", "MRSA"),
        add(p$name, p$id, D("2026-08-01"), D("2026-08-04"), "Blood C&S", "MRSA")))
p <- P(9007)
plant("Organism group OTHER", "not charted; in Incidence 'Other MDRO (not charted)' for 2026",
      add(p$name, p$id, D("2026-09-01"), D("2026-09-07"), "Pus C&S", "Other MDRO (write in status)"))
p <- P(9101)
plant("No specimen date", "not counted; listed under Incidence L14 as 'no specimen date'",
      add(p$name, p$id, D("2026-02-01"), NA, "BAL", "MRSA"))
p <- P(9102)
i <- add(p$name, p$id, D("2026-03-01"), D("2026-03-15"), "Blood C&S", "VRE")
rows[[i]]$date_specimen <- "15th March 2026"   # text, not a date
rows[[i]]$date_report <- "2026-03-17"
plant("Specimen date typed as text", "not counted; listed as 'date typed as text'", i)
p <- P(9103)
plant("Organism not on the Lists sheet",
      "not counted; listed as 'organism not mapped on Lists'; shown in Lists K",
      add(p$name, p$id, D("2026-04-01"), D("2026-04-20"), "Sputum", "Candida auris"))
p <- P(9104)
plant("Ward left blank", "red cell in Isolates; still counted (1 PSEUDOMONAS, May 2026)",
      add(p$name, p$id, D("2026-05-01"), D("2026-05-11"), "Wound swab", "MRO Pseudomonas aeruginosa", ward = ""))
p <- P(9105)
plant("Specimen date in 2024", "grey in Isolates; not counted in 2025 or 2026",
      add(p$name, p$id, D("2024-05-01"), D("2024-05-05"), "BAL", "MRSA"))

iso <- do.call(rbind, rows)
# Chronological, as entered; an undated row goes where its admission falls.
spec <- suppressWarnings(as.Date(iso$date_specimen, "%Y-%m-%d"))
ord <- order(ifelse(is.na(spec), as.Date(iso$date_admit), spec), seq_along(spec))
iso <- iso[ord, ]; spec <- spec[ord]
row_of <- match(seq_along(ord), ord) + 1      # original index -> Isolates row

# --- expected results, by the dashboard's rules ------------------------------------
xl_trim <- function(x) gsub(" +", " ", trimws(x))          # Excel TRIM
norm_rn <- function(v) {
  s <- gsub(" ", "", gsub("SB", "", toupper(v)))
  n <- suppressWarnings(as.numeric(s))
  ifelse(!is.na(n) & s != "", format(n, scientific = FALSE, trim = TRUE), toupper(xl_trim(v)))
}
lookup <- setNames(MAP, toupper(names(MAP)))
grp <- unname(lookup[toupper(xl_trim(iso$organism))]); grp[is.na(grp)] <- "UNMAPPED"
key <- paste(norm_rn(iso$id), toupper(xl_trim(iso$source)), toupper(xl_trim(iso$organism)), grp, sep = "-")
ym <- ifelse(is.na(spec), "", format(spec, "%Y-%m"))
keys_in <- function(y, m) key[ym == sprintf("%d-%02d", y, m)]

inpatients <- list()
for (y in YEARS) for (m in 1:12) {
  if (as.Date(sprintf("%d-%02d-01", y, m)) <= as.Date("2026-10-01"))  # Nov, Dec 2026 not entered yet
    inpatients[[sprintf("%d-%02d", y, m)]] <- sample(55:85, 1)
}

expected <- NULL
for (y in YEARS) for (m in 1:12) {
  prev <- if (m == 1) keys_in(y - 1, 12) else keys_in(y, m - 1)
  new <- setdiff(unique(keys_in(y, m)), prev)
  tin <- inpatients[[sprintf("%d-%02d", y, m)]]
  counts <- sapply(GROUPS, function(g) sum(endsWith(new, paste0("-", g))))
  for (g in c(GROUPS, "TOTAL")) {
    n <- if (g == "TOTAL") sum(counts) else counts[[g]]
    expected <- rbind(expected, data.frame(
      year = y, month = m, month_name = month.name[m], group = g, incidence = n,
      total_inpatients = if (is.null(tin)) "" else tin,
      prevalence_rate_pct = if (is.null(tin)) "" else sprintf("%.2f", n / tin * 100)))
  }
}
problems <- sum((iso$id != "" & iso$date_specimen == "") |
                (iso$date_specimen != "" & is.na(spec)) | grp == "UNMAPPED")
other <- sapply(YEARS, function(y) sum(grp == "OTHER" & !is.na(spec) & format(spec, "%Y") == y))
latest <- max(spec[!is.na(spec) & format(spec, "%Y") == "2026"])

# --- write ------------------------------------------------------------------------
w <- function(df, file) {
  path <- file.path(out, file)
  write.csv(df, path, row.names = FALSE, na = "", fileEncoding = "UTF-8")
  # Start with a byte-order mark, so Excel reads the file as UTF-8.
  body <- readBin(path, "raw", file.size(path))
  writeBin(c(as.raw(c(0xEF, 0xBB, 0xBF)), body), path)
}
w(iso[, HEADERS], "isolates.csv")
months <- expand.grid(m = 1:12, y = YEARS)
w(data.frame(month = sprintf("%d-%02d-01", months$y, months$m),
             total_inpatients = sapply(sprintf("%d-%02d", months$y, months$m),
                                       function(k) if (is.null(inpatients[[k]])) "" else inpatients[[k]])),
  "inpatients.csv")
checks <- data.frame(
  year = c("check", "check", "check", "check"), month = "", month_name = "",
  group = c("Incidence L6 Rows not counted (any year)",
            "Incidence L9 Other MDRO (not charted), year 2025",
            "Incidence L9 Other MDRO (not charted), year 2026",
            "Incidence J2 UPDATE, year 2026"),
  incidence = c(problems, other[1], other[2],
                paste(as.integer(format(latest, "%d")), format(latest, "%b %Y"))),
  total_inpatients = "", prevalence_rate_pct = "")
w(rbind(expected, checks), "expected.csv")
pl <- do.call(rbind, lapply(planted, function(p) {
  r <- rows[[p$i]]
  data.frame(isolates_row = row_of[p$i], id = r$id, date_specimen = r$date_specimen,
             source = r$source, organism = r$organism, what_it_tests = p$what, expected = p$expect)
}))
w(pl[order(pl$isolates_row), ], "planted.csv")

cat(sprintf("%d isolates (%d background patients), %d planted rows; written to %s\n",
            nrow(iso), pid, length(planted), normalizePath(out)))
