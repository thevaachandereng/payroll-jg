library(shiny)
library(readxl)
library(dplyr)
library(tibble)
library(openxlsx)
library(zip)
library(processx)   # LibreOffice
library(blastula)   # email

# =====================================================
# SAMPLE DATA (DEFAULT)
# =====================================================
sample_data <- tribble(
  ~`STAFF NAME`, ~`BANK NAME`, ~`ACCOUNT NUMBER`, ~`IDENTIFICATION CARD`,
  ~BASIC, ~`ANNUAL LEAVE`, ~ABSENCE, ~`MEDICAL LEAVE`, ~OT, ~SUNDAY,
  ~`ALLOWANCE`, ~`COMMISSION`,
  ~`CASH ADVANCE COMPANY`, ~`CASH ADVANCE MANAGER`,
  ~`EMPLOYER EPF RATE`,
  ~`MARITAL STATUS`, ~CHILDREN, ~EMAIL, ~SKBBK,

  "Ali Ahmad", "Maybank", "123-456-789", "900101-10-1234",
  3500, 1, 0, 0, 10, 4,
  100, 250,
  200, 0,
  0.13,
  "married_spouse_not_working", 2, "thevaasiinen@gmail.com", TRUE)

  # "Siti Noor", "CIMB", "987-654-321", "920202-08-5678",
  # 4200, 0, 2, 0, 5, 0,
  # 150, 0,
  # 0, 100,
  # 0.13,
  # "single", 0,
  #
  # "Kumar Raj", "RHB", "555-222-888", "880303-14-9988",
  # 5000, 2, 0, 1, 12, 6,
  # 300, 500,
  # 300, 0,
  # 0.13,
  # "married_spouse_working", 1,
  #
  # "Aisyah Rahman", "Hong Leong", "444-111-777", "950505-09-4455",
  # 2800, 0, 1, 0, 0, 0,
  # 80, 0,
  # 0, 0,
  # 0.13,
  # "single", 0,
  #
  # "Daniel Wong", "Public Bank", "333-999-666", "870707-01-3322",
  # 6000, 1, 0, 0, 20, 8,
  # 200, 800,
  # 0, 0,
  # 0.13,
  # "married_spouse_working", 3,
  #
  # "Nur Aina Zulkifli", "AmBank", "222-888-555", "990909-06-7788",
  # 3200, 0, 0, 0, 6, 2,
  # 120, 100,
  # 100, 50,
  # 0.13,
  # "single", 0,
  #
  # "Mohd Firdaus", "BSN", "111-777-444", "850404-02-6611",
  # 3800, 3, 2, 0, 4, 0,
  # 150, 0,
  # 0, 0,
  # 0.13,
  # "married_spouse_not_working", 4,
  #
  # "Rachel Tan", "Maybank", "666-555-333", "930808-12-2244",
  # 4500, 0, 0, 2, 15, 5,
  # 220, 300,
  # 150, 0,
  # 0.13,
  # "single", 0
#)




# =====================================================
# HELPERS
# =====================================================
lookup_band <- function(tbl, wage) {
  tbl %>% filter(wage > wage_low, wage <= wage_high) %>% slice(1)
}

# =====================================================
# UPLOAD ROBUSTNESS HELPERS
# =====================================================
ensure_col <- function(df, col, default) {
  if (!col %in% names(df)) df[[col]] <- default
  df
}
as_num0 <- function(x) suppressWarnings(as.numeric(tidyr::replace_na(x, 0)))

normalize_marital <- function(x) {
  x <- stringr::str_trim(as.character(x))
  x <- ifelse(is.na(x) | x == "", "single", x)
  x
}

template_path <- "employeeslip.xlsx"

# =====================================================
# SOCSO TABLE — Act 4 + SKBBK / Lindung 24 Jam (eff. 1 June 2026)
# First Category: employer EI+Invalidity, employee Invalidity, NEW employee SKBBK
# Second Category: employer EI only (employee SKBBK shown via skbbk column, same wage band)
# Source: PERKESO "NewContributionRateIncludingSKBBK.pdf"
# =====================================================
socso_act4 <- tribble(
  ~wage_low, ~wage_high,
  ~employer_fc, ~employee_fc, ~employee_skbbk, ~total_fc,
  ~employer_sc,

  0,    30,   0.40,  0.10,  0.20,   0.70,  0.30,
  30,    50,   0.70,  0.20,  0.30,   1.20,  0.50,
  50,    70,   1.10,  0.30,  0.50,   1.90,  0.80,
  70,   100,   1.50,  0.40,  0.65,   2.55,  1.10,
  100,   140,   2.10,  0.60,  0.90,   3.60,  1.50,
  140,   200,   2.95,  0.85,  1.25,   5.05,  2.10,
  200,   300,   4.35,  1.25,  1.85,   7.45,  3.10,
  300,   400,   6.15,  1.75,  2.65,  10.55,  4.40,
  400,   500,   7.85,  2.25,  3.35,  13.45,  5.60,
  500,   600,   9.65,  2.75,  4.15,  16.55,  6.90,
  600,   700,  11.35,  3.25,  4.85,  19.45,  8.10,
  700,   800,  13.15,  3.75,  5.65,  22.55,  9.40,
  800,   900,  14.85,  4.25,  6.35,  25.45, 10.60,
  900,  1000,  16.65,  4.75,  7.15,  28.55, 11.90,

  1000,  1100,  18.35,  5.25,  7.85,  31.45, 13.10,
  1100,  1200,  20.15,  5.75,  8.65,  34.55, 14.40,
  1200,  1300,  21.85,  6.25,  9.35,  37.45, 15.60,
  1300,  1400,  23.65,  6.75, 10.15,  40.55, 16.90,
  1400,  1500,  25.35,  7.25, 10.85,  43.45, 18.10,
  1500,  1600,  27.15,  7.75, 11.65,  46.55, 19.40,
  1600,  1700,  28.85,  8.25, 12.35,  49.45, 20.60,
  1700,  1800,  30.65,  8.75, 13.15,  52.55, 21.90,
  1800,  1900,  32.35,  9.25, 13.85,  55.45, 23.10,
  1900,  2000,  34.15,  9.75, 14.65,  58.55, 24.40,

  2000,  2100,  35.85, 10.25, 15.35,  61.45, 25.60,
  2100,  2200,  37.65, 10.75, 16.15,  64.55, 26.90,
  2200,  2300,  39.35, 11.25, 16.85,  67.45, 28.10,
  2300,  2400,  41.15, 11.75, 17.65,  70.55, 29.40,
  2400,  2500,  42.85, 12.25, 18.35,  73.45, 30.60,
  2500,  2600,  44.65, 12.75, 19.15,  76.55, 31.90,
  2600,  2700,  46.35, 13.25, 19.85,  79.45, 33.10,
  2700,  2800,  48.15, 13.75, 20.65,  82.55, 34.40,
  2800,  2900,  49.85, 14.25, 21.35,  85.45, 35.60,
  2900,  3000,  51.65, 14.75, 22.15,  88.55, 36.90,

  3000,  3100,  53.35, 15.25, 22.85,  91.45, 38.10,
  3100,  3200,  55.15, 15.75, 23.65,  94.55, 39.40,
  3200,  3300,  56.85, 16.25, 24.35,  97.45, 40.60,
  3300,  3400,  58.65, 16.75, 25.15, 100.55, 41.90,
  3400,  3500,  60.35, 17.25, 25.85, 103.45, 43.10,
  3500,  3600,  62.15, 17.75, 26.65, 106.55, 44.40,
  3600,  3700,  63.85, 18.25, 27.35, 109.45, 45.60,
  3700,  3800,  65.65, 18.75, 28.15, 112.55, 46.90,
  3800,  3900,  67.35, 19.25, 28.85, 115.45, 48.10,
  3900,  4000,  69.15, 19.75, 29.65, 118.55, 49.40,

  4000,  4100,  70.85, 20.25, 30.35, 121.45, 50.60,
  4100,  4200,  72.65, 20.75, 31.15, 124.55, 51.90,
  4200,  4300,  74.35, 21.25, 31.85, 127.45, 53.10,
  4300,  4400,  76.15, 21.75, 32.65, 130.55, 54.40,
  4400,  4500,  77.85, 22.25, 33.35, 133.45, 55.60,
  4500,  4600,  79.65, 22.75, 34.15, 136.55, 56.90,
  4600,  4700,  81.35, 23.25, 34.85, 139.45, 58.10,
  4700,  4800,  83.15, 23.75, 35.65, 142.55, 59.40,
  4800,  4900,  84.85, 24.25, 36.35, 145.45, 60.60,
  4900,  5000,  86.65, 24.75, 37.15, 148.55, 61.90,

  5000,  5100,  88.35, 25.25, 37.85, 151.45, 63.10,
  5100,  5200,  90.15, 25.75, 38.65, 154.55, 64.40,
  5200,  5300,  91.85, 26.25, 39.35, 157.45, 65.60,
  5300,  5400,  93.65, 26.75, 40.15, 160.55, 66.90,
  5400,  5500,  95.35, 27.25, 40.85, 163.45, 68.10,
  5500,  5600,  97.15, 27.75, 41.65, 166.55, 69.40,
  5600,  5700,  98.85, 28.25, 42.35, 169.45, 70.60,
  5700,  5800, 100.65, 28.75, 43.15, 172.55, 71.90,
  5800,  5900, 102.35, 29.25, 43.85, 175.45, 73.10,
  5900,  6000, 104.15, 29.75, 44.65, 178.55, 74.40,

  6000,    Inf, 104.15, 29.75, 44.65, 178.55, 74.40
)

calc_socso_fc <- function(wage, over_60 = FALSE) {
  r <- socso_act4 %>%
    filter(wage > wage_low, wage <= wage_high) %>%
    slice(1)

  if (over_60) {
    # Second Category: employer pays EI-only rate, employee invalidity = 0,
    # employee still pays SKBBK
    r %>% transmute(
      employer_fc    = employer_sc,
      employee_fc    = 0,
      employee_skbbk = employee_skbbk,
      total_fc       = employer_sc + employee_skbbk
    )
  } else {
    r %>% select(employer_fc, employee_fc, employee_skbbk, total_fc)
  }
}

# =====================================================
# EIS TABLE 2025
# =====================================================
eis_act800 <- tribble(
  ~wage_low, ~wage_high, ~employer_eis, ~employee_eis, ~total_eis,

  0,    30,  0.05,  0.05,  0.10,
  30,    50,  0.10,  0.10,  0.20,
  50,    70,  0.15,  0.15,  0.30,
  70,   100,  0.20,  0.20,  0.40,
  100,   140,  0.25,  0.25,  0.50,
  140,   200,  0.35,  0.35,  0.70,
  200,   300,  0.50,  0.50,  1.00,
  300,   400,  0.70,  0.70,  1.40,
  400,   500,  0.90,  0.90,  1.80,
  500,   600,  1.10,  1.10,  2.20,
  600,   700,  1.30,  1.30,  2.60,
  700,   800,  1.50,  1.50,  3.00,
  800,   900,  1.70,  1.70,  3.40,
  900,  1000,  1.90,  1.90,  3.80,

  1000,  1100,  2.10,  2.10,  4.20,
  1100,  1200,  2.30,  2.30,  4.60,
  1200,  1300,  2.50,  2.50,  5.00,
  1300,  1400,  2.70,  2.70,  5.40,
  1400,  1500,  2.90,  2.90,  5.80,
  1500,  1600,  3.10,  3.10,  6.20,
  1600,  1700,  3.30,  3.30,  6.60,
  1700,  1800,  3.50,  3.50,  7.00,
  1800,  1900,  3.70,  3.70,  7.40,
  1900,  2000,  3.90,  3.90,  7.80,

  2000,  2100,  4.10,  4.10,  8.20,
  2100,  2200,  4.30,  4.30,  8.60,
  2200,  2300,  4.50,  4.50,  9.00,
  2300,  2400,  4.70,  4.70,  9.40,
  2400,  2500,  4.90,  4.90,  9.80,
  2500,  2600,  5.10,  5.10, 10.20,
  2600,  2700,  5.30,  5.30, 10.60,
  2700,  2800,  5.50,  5.50, 11.00,
  2800,  2900,  5.70,  5.70, 11.40,
  2900,  3000,  5.90,  5.90, 11.80,

  3000,  3100,  6.10,  6.10, 12.20,
  3100,  3200,  6.30,  6.30, 12.60,
  3200,  3300,  6.50,  6.50, 13.00,
  3300,  3400,  6.70,  6.70, 13.40,
  3400,  3500,  6.90,  6.90, 13.80,
  3500,  3600,  7.10,  7.10, 14.20,
  3600,  3700,  7.30,  7.30, 14.60,
  3700,  3800,  7.50,  7.50, 15.00,
  3800,  3900,  7.70,  7.70,  15.40,
  3900,  4000,  7.90,  7.90,  15.80,

  4000,  4100,  8.10,  8.10,  16.20,
  4100,  4200,  8.30,  8.30,  16.60,
  4200,  4300,  8.50,  8.50,  17.00,
  4300,  4400,  8.70,  8.70,  17.40,
  4400,  4500,  8.90,  8.90,  17.80,
  4500,  4600,  9.10,  9.10,  18.20,
  4600,  4700,  9.30,  9.30,  18.60,
  4700,  4800,  9.50,  9.50,  19.00,
  4800,  4900,  9.70,  9.70,  19.40,
  4900,  5000,  9.90,  9.90,  19.80,

  5000,  5100, 10.10, 10.10, 20.20,
  5100,  5200, 10.30, 10.30, 20.60,
  5200,  5300, 10.50, 10.50, 21.00,
  5300,  5400, 10.70, 10.70, 21.40,
  5400,  5500, 10.90, 10.90, 21.80,
  5500,  5600, 11.10, 11.10, 22.20,
  5600,  5700, 11.30, 11.30, 22.60,
  5700,  5800, 11.50, 11.50, 23.00,
  5800,  5900, 11.70, 11.70, 23.40,
  5900,  6000, 11.90, 11.90, 23.80,

  6000,   Inf, 11.90, 11.90, 23.80
)

calc_eis <- function(wage, over_60 = FALSE) {
  # EIS (Act 800) covers ages 18-60 only: no contribution either side at 60+
  if (over_60) {
    return(tibble::tibble(employer_eis = 0, employee_eis = 0, total_eis = 0))
  }
  eis_act800 %>%
    filter(wage > wage_low, wage <= wage_high) %>%
    slice(1) %>%
    select(employer_eis, employee_eis, total_eis)
}


# =====================================================
# EPF BANDED HELPERS (used for PCB relief only — actual
# EPF deduction stays rate-based per this app's rules)
# =====================================================
epf_upper <- function(s) {
  ifelse(
    s <= 10, 0,
    ifelse(
      s <= 20, ceiling(s / 10) * 10,
      ifelse(
        s <= 5000, ceiling(s / 20) * 20,
        ifelse(
          s <= 20000, ceiling(s / 100) * 100,
          s
        )
      )
    )
  )
}

calc_epf <- function(wage, over_60 = FALSE) {

  if (wage <= 10) {
    return(tibble::tibble(
      employee = 0,
      employer = 0,
      total = 0
    ))
  }

  if (wage <= 20000) {

    u <- epf_upper(wage)

    if (!over_60) {
      employee <- ceiling(u * 0.11)
      # Jadual Ketiga: employer 13% only up to RM5,000 monthly wage, 12% above
      employer <- ceiling(u * ifelse(wage <= 5000, 0.13, 0.12))
    } else {
      employee <- 0
      employer <- ceiling(u * 0.04)
    }

    return(tibble::tibble(
      employee = employee,
      employer = employer,
      total = employee + employer
    ))
  }

  if (!over_60) {
    emp_raw <- wage * 0.11
    er_raw  <- wage * 0.12
  } else {
    emp_raw <- 0
    er_raw  <- wage * 0.04
  }

  total <- ceiling(emp_raw + er_raw)

  tibble::tibble(
    employee = emp_raw,
    employer = er_raw,
    total = total
  )
}

# =====================================================
# INCOME TAX - LHDN Computerised MTD (PCB) formula
# Source: Spesifikasi Kaedah Pengiraan Berkomputer PCB 2026 (hasil.gov.my)
# Month-1 convention: n = 11, no accumulated YTD values, LP = 0
# =====================================================
trunc2 <- function(x) trunc(x * 100) / 100

mtd_round_5sen <- function(x) {
  # Spec E.2: round UP to the nearest five cents (1-4 sen -> 5; 6-9 sen -> 10)
  ceiling(x * 20) / 20
}

calc_pcb <- function(monthly_salary, status, children, epf_employee_monthly) {
  n <- 11  # balance of months in the year (January convention)

  # K1: EPF for current month; K2: estimated EPF for remaining months,
  # both subject to the RM4,000/yr qualifying amount
  K1 <- min(epf_employee_monthly, 4000)
  K2 <- trunc2(min((4000 - K1) / n, K1))

  D  <- 9000                                                        # individual
  S  <- ifelse(status == "married_spouse_not_working", 4000, 0)     # spouse
  QC <- 2000 * children                                             # children

  P <- trunc2((monthly_salary - K1) + (monthly_salary - K2) * n - D - S - QC)

  if (P <= 5000) return(0)

  # Table 1 (YA2026): B embeds the individual (and spouse, Category 2) rebate
  cat2 <- status == "married_spouse_not_working"
  if      (P <= 20000)   { M <- 5000;    R <- 0.01; B <- ifelse(cat2, -800, -400) }
  else if (P <= 35000)   { M <- 20000;   R <- 0.03; B <- ifelse(cat2, -650, -250) }
  else if (P <= 50000)   { M <- 35000;   R <- 0.06; B <- 600 }
  else if (P <= 70000)   { M <- 50000;   R <- 0.11; B <- 1500 }
  else if (P <= 100000)  { M <- 70000;   R <- 0.19; B <- 3700 }
  else if (P <= 400000)  { M <- 100000;  R <- 0.25; B <- 9400 }
  else if (P <= 600000)  { M <- 400000;  R <- 0.26; B <- 84400 }
  else if (P <= 2000000) { M <- 600000;  R <- 0.28; B <- 136400 }
  else                   { M <- 2000000; R <- 0.30; B <- 528400 }

  annual <- trunc2((P - M) * R) + B
  if (annual <= 0) return(0)

  mtd <- mtd_round_5sen(trunc2(annual / (n + 1)))

  # Spec E.3: below RM10 the employer is not required to deduct
  if (mtd < 10) return(0)
  mtd
}

make_unique_sheet_name <- function(name, existing) {
  base <- substr(name, 1, 28)
  i <- 1
  new_name <- base
  while (new_name %in% existing) {
    new_name <- paste0(base, "_", i)
    i <- i + 1
  }
  new_name
}

find_qpdf <- function() {
  paths <- c(
    "/opt/homebrew/bin/qpdf",
    "/usr/local/bin/qpdf",
    "/usr/bin/qpdf",
    "C:/Program Files/qpdf/bin/qpdf.exe"
  )
  p <- paths[file.exists(paths)]
  if (length(p) == 0) stop("qpdf not found")
  p[1]
}

get_ic_password <- function(ic) {
  digits <- gsub("\\D", "", ic)
  substr(digits, nchar(digits) - 3, nchar(digits))
}

encrypt_pdf <- function(input, output, password) {
  processx::run(
    find_qpdf(),
    c("--encrypt", password, password, "256", "--", input, output),
    error_on_status = TRUE
  )
}


excel_to_pdf <- function(xlsx, out_dir) {
  soffice <- if (.Platform$OS.type == "windows") {
    "C:/Program Files/LibreOffice/program/soffice.exe"
  } else {
    "/Applications/LibreOffice.app/Contents/MacOS/soffice"
  }

  processx::run(
    soffice,
    c("--headless", "--convert-to", "pdf", "--outdir", out_dir, xlsx),
    error_on_status = TRUE
  )
}

generate_payslip_files <- function(emp, pay_month, pay_date, tmp_dir) {

  safe <- gsub("[^[:alnum:] _-]", "", emp$`STAFF NAME`)

  xlsx <- file.path(tmp_dir, paste0(safe, "_", pay_month, ".xlsx"))
  pdf  <- file.path(tmp_dir, paste0(safe, "_", pay_month, ".pdf"))
  enc  <- file.path(tmp_dir, paste0(safe, "_", pay_month, "_protected.pdf"))

  wb <- openxlsx::loadWorkbook("employeeslip.xlsx")

  write_one_payslip(
    wb, "Template", emp,
    pay_month = pay_month,
    pay_date  = pay_date
  )

  openxlsx::saveWorkbook(wb, xlsx, overwrite = TRUE)
  excel_to_pdf(xlsx, tmp_dir)

  pwd <- get_ic_password(emp$`IDENTIFICATION CARD`)
  encrypt_pdf(pdf, enc, pwd)

  list(pdf = enc, password = pwd)
}

write_one_payslip <- function(wb, sheet, emp, pay_month, pay_date) {
  # Header
  writeData(wb, sheet, emp$`STAFF NAME`,          startCol = 2, startRow = 2) # B2
  writeData(wb, sheet, emp$`IDENTIFICATION CARD`, startCol = 2, startRow = 3) # B3
  writeData(wb, sheet, pay_month,                 startCol = 4, startRow = 2) # D2
  writeData(wb, sheet, as.character(pay_date),    startCol = 4, startRow = 3) # D3

  # Earnings
  writeData(wb, sheet, emp$BASIC,                  startCol = 2, startRow = 6)  # B6
  writeData(wb, sheet, emp$OVERTIME,               startCol = 2, startRow = 7)  # B7
  writeData(wb, sheet, emp$`ATTENDANCE ALLOWANCE`, startCol = 2, startRow = 8)  # B8
  writeData(wb, sheet, emp$`SUNDAY PAY`,           startCol = 2, startRow = 9)  # B9
  writeData(wb, sheet, emp$`ALLOWANCE`,            startCol = 2, startRow = 10) # B10
  writeData(wb, sheet, emp$`COMMISSION`,           startCol = 2, startRow = 11) # B11
  writeData(wb, sheet, emp$`GROSS SALARY`,         startCol = 2, startRow = 12) # B12


  # Deductions
  writeData(wb, sheet, emp$`EMPLOYEE EPF`,         startCol = 4, startRow = 6)  # D6
  writeData(wb, sheet, round(emp$`EMPLOYEE SOCSO` + emp$`EMPLOYEE SKBBK`, 2), startCol = 4, startRow = 7)  # D7 (SOCSO + SKBBK)
  writeData(wb, sheet, emp$`NO PAY LEAVE`,         startCol = 4, startRow = 8)  # D8 (unpaid basic due to absence)
  writeData(wb, sheet, emp$`EMPLOYEE EIS`,         startCol = 4, startRow = 9)  # D9
  writeData(wb, sheet, emp$`INCOME TAX`,           startCol = 4, startRow = 10) # D10
  writeData(wb, sheet, emp$`TOTAL DEDUCTIONS`,     startCol = 4, startRow = 12) # D12

  cash_adv <- emp$`CASH ADVANCE COMPANY` + emp$`CASH ADVANCE MANAGER`
  writeData(wb, sheet, cash_adv,                   startCol = 4, startRow = 11) # D11

  # Employer + bank + net pay
  writeData(wb, sheet, emp$`EMPLOYER EPF`,   startCol = 1, startRow = 16) # A16
  writeData(wb, sheet, emp$`EMPLOYER SOCSO`, startCol = 2, startRow = 16) # B16
  writeData(wb, sheet, emp$`EMPLOYER EIS`,   startCol = 2, startRow = 17) # B17
  writeData(wb, sheet, emp$`BANK NAME`,      startCol = 3, startRow = 16) # C16
  writeData(wb, sheet, emp$`ACCOUNT NUMBER`, startCol = 3, startRow = 17) # C17
  writeData(wb, sheet, emp$`FINAL PAY`,      startCol = 4, startRow = 18) # D18
}


# =====================================================
# UI (behind login — see output$auth_ui in server)
# =====================================================
ui <- fluidPage(
  uiOutput("auth_ui")
)

app_ui <- fluidPage(
  titlePanel("Malaysia Payroll + SOCSO/EIS + Tax (Per Employee)"),
  sidebarLayout(
    sidebarPanel(
      fileInput("file", "Upload Excel (optional)", accept = ".xlsx"),

      numericInput("days", "Working Days", 26, min = 20, max = 31),
      numericInput("hours", "Hours per Day", 8, min = 4, max = 12),

      numericInput("attendance_allowance", "Attendance Allowance (RM)", 200, min = 0, max = 10000),
      numericInput("attendance_threshold", "Attendance Allowance Threshold (RM)", 6000, min = 0),

      numericInput("ot_multiplier", "OT Multiplier", 1.5, step = 0.1),
      selectInput("ot_base", "OT Base",
                  c("Basic only" = "basic",
                    "Basic + Attendance Allowance" = "basic_att")),

      numericInput("sunday_multiplier", "Sunday Multiplier", 2.0, step = 0.1),
      selectInput("sunday_base", "Sunday Base",
                  c("Basic only" = "basic",
                    "Basic + Attendance Allowance" = "basic_att")),

      numericInput("epf_employee_rate", "EPF Employee Rate", 0.11, step = 0.01),
      textInput("pay_month", "Pay Month (e.g. August 2025)", "August 2025"),
      dateInput("pay_date", "Pay Date", value = Sys.Date()),

      hr(),
      downloadButton("download_sample", "Download Sample Excel")
    ),
    mainPanel(
      h4("Final Payroll Table"),
      tableOutput("final_tbl"),
      br(),
      downloadButton("download_csv", "Download CSV"),
      downloadButton("download_excel", "Download Excel"),
      downloadButton("download_payslips", "Download Payslips (Excel)"),
      actionButton("email_all", "📧 Email Payslips (PDF)"),
      verbatimTextOutput("email_status"),
      hr(),
      h4("Bank Transfer Summary"),
      tableOutput("bank_tbl"),
      br(),
      downloadButton("download_bank_csv", "Download Bank Summary (CSV)"),
      downloadButton("download_bank_excel", "Download Bank Summary (Excel)")
    )
  )
)

generate_single_payslip <- function(
    emp,
    pay_month,
    pay_date,
    template_path,
    output_file
) {

  wb <- loadWorkbook(template_path)
  sheet <- names(wb)[1]  # template sheet

  # ------------------
  # HEADER
  # ------------------

  writeData(wb, sheet, emp$`STAFF NAME`, "B2", overwrite = TRUE)
  writeData(wb, sheet, emp$`IDENTIFICATION CARD`, "B3", overwrite = TRUE)
  writeData(wb, sheet, pay_month, "D2", overwrite = TRUE)
  writeData(wb, sheet, pay_date, "D3", overwrite = TRUE)

  writeData(wb, sheet, emp$BASIC, "B6", overwrite = TRUE)
  writeData(wb, sheet, emp$OVERTIME, "B7", overwrite = TRUE)
  writeData(wb, sheet, emp$`ATTENDANCE ALLOWANCE`, "B8", overwrite = TRUE)
  writeData(wb, sheet, emp$`SUNDAY PAY`, "B9", overwrite = TRUE)
  writeData(wb, sheet, emp$`ALLOWANCE`, "B10", overwrite = TRUE)
  writeData(wb, sheet, emp$`COMMISSION`, "B11", overwrite = TRUE)
  writeData(wb, sheet, emp$`GROSS SALARY`, "B12", overwrite = TRUE)

  writeData(wb, sheet, emp$`EMPLOYEE EPF`, "D6", overwrite = TRUE)
  writeData(wb, sheet, round(emp$`EMPLOYEE SOCSO` + emp$`EMPLOYEE SKBBK`, 2), "D7", overwrite = TRUE)
  writeData(wb, sheet, emp$`NO PAY LEAVE`, "D8", overwrite = TRUE)
  writeData(wb, sheet, emp$`EMPLOYEE EIS`, "D9", overwrite = TRUE)
  writeData(wb, sheet, emp$`INCOME TAX`, "D10", overwrite = TRUE)
  writeData(wb, sheet, emp$`TOTAL DEDUCTIONS`, "D12", overwrite = TRUE) # D12

  advance_total <- emp$`CASH ADVANCE COMPANY` + emp$`CASH ADVANCE MANAGER`
  writeData(wb, sheet, advance_total, "D11", overwrite = TRUE)

  writeData(wb, sheet, emp$`EMPLOYER EPF`,   "A16", overwrite = TRUE)
  writeData(wb, sheet, emp$`EMPLOYER SOCSO`, "B16", overwrite = TRUE)
  writeData(wb, sheet, emp$`EMPLOYER EIS`,   "B17", overwrite = TRUE)  # ✅
  writeData(wb, sheet, emp$`BANK NAME`,      "C16", overwrite = TRUE)  # ✅
  writeData(wb, sheet, emp$`ACCOUNT NUMBER`, "C17", overwrite = TRUE)  # ✅
  writeData(wb, sheet, emp$`FINAL PAY`,      "D18", overwrite = TRUE)

  saveWorkbook(wb, output_file, overwrite = TRUE)

}




# =====================================================
# SERVER
# =====================================================
server <- function(input, output) {

  # -------------------------
  # AUTHENTICATION
  # -------------------------
  authed <- reactiveVal(FALSE)

  output$auth_ui <- renderUI({
    if (!authed()) {
      fluidPage(
        titlePanel("Payroll Login"),
        wellPanel(
          passwordInput("pwd", "Password"),
          actionButton("login", "Login"),
          br(), br(),
          textOutput("login_msg")
        )
      )
    } else {
      app_ui
    }
  })

  observeEvent(input$login, {
    if (identical(input$pwd, "juaragemilang")) {
      authed(TRUE)
    }
  })

  output$login_msg <- renderText({
    if (!authed() && !is.null(input$login)) "❌ Wrong password"
  })

  raw_data <- reactive({
    df <- if (is.null(input$file)) {
      sample_data
    } else {
      read_excel(input$file$datapath)
    }

    # Ensure required columns exist (robust to missing/partial uploads)
    df <- ensure_col(df, "STAFF NAME", "")
    df <- ensure_col(df, "IDENTIFICATION CARD", "")
    df <- ensure_col(df, "ACCOUNT NUMBER", "")
    df <- ensure_col(df, "BANK NAME", "")
    df <- ensure_col(df, "EMAIL", "")
    df <- ensure_col(df, "MARITAL STATUS", "single")

    df <- ensure_col(df, "BASIC", 0)
    df <- ensure_col(df, "ANNUAL LEAVE", 0)
    df <- ensure_col(df, "ABSENCE", 0)
    df <- ensure_col(df, "MEDICAL LEAVE", 0)
    df <- ensure_col(df, "OT", 0)
    df <- ensure_col(df, "SUNDAY", 0)
    df <- ensure_col(df, "CHILDREN", 0)
    df <- ensure_col(df, "ALLOWANCE", 0)
    df <- ensure_col(df, "COMMISSION", 0)
    df <- ensure_col(df, "CASH ADVANCE COMPANY", 0)
    df <- ensure_col(df, "CASH ADVANCE MANAGER", 0)
    df <- ensure_col(df, "OVER_60", FALSE)
    df <- ensure_col(df, "SKBBK", TRUE)

    df <- df %>%
      mutate(
        `MARITAL STATUS` = normalize_marital(`MARITAL STATUS`),
        EMAIL            = as.character(tidyr::replace_na(EMAIL, "")),
        BASIC            = as_num0(BASIC),
        `ANNUAL LEAVE`   = as_num0(`ANNUAL LEAVE`),
        ABSENCE          = as_num0(ABSENCE),
        `MEDICAL LEAVE`  = as_num0(`MEDICAL LEAVE`),
        OT               = as_num0(OT),
        SUNDAY           = as_num0(SUNDAY),
        CHILDREN         = as_num0(CHILDREN),
        `ALLOWANCE`   = as_num0(`ALLOWANCE`),
        `COMMISSION`  = as_num0(`COMMISSION`),
        `CASH ADVANCE COMPANY` = as_num0(`CASH ADVANCE COMPANY`),
        `CASH ADVANCE MANAGER` = as_num0(`CASH ADVANCE MANAGER`)
      )

    # Employer EPF rate column (per-employee, default 13%)
    df <- ensure_col(df, "EMPLOYER EPF RATE", 0.13)
    df$`EMPLOYER EPF RATE` <- suppressWarnings(as.numeric(df$`EMPLOYER EPF RATE`))
    df$`EMPLOYER EPF RATE`[is.na(df$`EMPLOYER EPF RATE`)] <- 0.13

    # OPTIONAL EPF AGE FLAG
    df$OVER_60 <- as.logical(df$OVER_60)
    df$OVER_60[is.na(df$OVER_60)] <- FALSE

    # OPTIONAL SKBBK FLAG (default TRUE = deduct; set FALSE to opt out)
    df$SKBBK <- as.logical(df$SKBBK)
    df$SKBBK[is.na(df$SKBBK)] <- TRUE

    df
  })


  payroll <- reactive({
    df <- raw_data()

    df %>%
      mutate(
        # ---- daily / leave
        `DAILY PAY` = BASIC / input$days,
        `NO PAY LEAVE` = ifelse(ABSENCE > 0, `DAILY PAY` * ABSENCE, 0),
        `BASIC - NO PAY LEAVE` = BASIC - `NO PAY LEAVE`,

        # ---- attendance allowance (conditional; paid only if no absence and under threshold)
        `ATTENDANCE ALLOWANCE` =
          ifelse(ABSENCE > 0 | `MEDICAL LEAVE` > 2 | BASIC > input$attendance_threshold, 0,
          input$attendance_allowance
          ),


        # ---- OT base: include attendance ONLY if selected AND no absence
        ot_base_salary =
          ifelse(
            input$ot_base == "basic_att" & ABSENCE == 0 & `MEDICAL LEAVE` < 3,
            BASIC + `ATTENDANCE ALLOWANCE`,
            BASIC
          ),

        `OT/HOUR` = ot_base_salary / input$days / input$hours * input$ot_multiplier,
        OVERTIME  = `OT/HOUR` * OT,

        # ---- Sunday base (daily count, optional attendance allowance)
        sunday_base_salary =
          ifelse(
            input$sunday_base == "basic_att" & ABSENCE == 0 & `MEDICAL LEAVE` < 3,
            BASIC + `ATTENDANCE ALLOWANCE`,
            BASIC
          ),

        `SUNDAY PAY` =
          ifelse(
            SUNDAY > 0,
            sunday_base_salary / input$days * input$sunday_multiplier * SUNDAY,
            0
          ),

        # ---- statutory wage EXCLUDES attendance allowance
        `STATUTORY WAGE` =
          `BASIC - NO PAY LEAVE` + OVERTIME + `SUNDAY PAY`,


        # ---- gross display (includes attendance allowance; transport excluded)
        `GROSS SALARY` =
          `STATUTORY WAGE` + `ATTENDANCE ALLOWANCE` + `ALLOWANCE` + `COMMISSION`,

        # ---- EPF (basic - no pay leave)
        `EMPLOYEE EPF` = ifelse(OVER_60, 0,
                                ceiling(`BASIC - NO PAY LEAVE` * input$epf_employee_rate)),
        `EMPLOYER EPF` = ceiling(`BASIC - NO PAY LEAVE` *
                                   ifelse(OVER_60, 0.04, `EMPLOYER EPF RATE`))
      ) %>%
      rowwise() %>%
      mutate(
        # ---- SOCSO & EIS on STATUTORY WAGE (NOT gross, so attendance excluded)
        socso = list(calc_socso_fc(`STATUTORY WAGE`, over_60 = OVER_60)),
        eis   = list(calc_eis(`STATUTORY WAGE`, over_60 = OVER_60)),

        `EMPLOYER SOCSO` = socso$employer_fc,
        `EMPLOYEE SOCSO` = socso$employee_fc,
        `EMPLOYEE SKBBK` = ifelse(SKBBK, socso$employee_skbbk, 0),

        `EMPLOYER EIS` = eis$employer_eis,
        `EMPLOYEE EIS` = eis$employee_eis,

        # ---- Income tax (PCB) on STATUTORY WAGE (attendance excluded)
        `INCOME TAX` = calc_pcb(
          monthly_salary       = `STATUTORY WAGE`,
          status               = `MARITAL STATUS`,
          children             = CHILDREN,
          epf_employee_monthly = calc_epf(`BASIC - NO PAY LEAVE`, over_60 = OVER_60)$employee
        ),

        # ---- TOTAL EMPLOYER COST (you pay attendance allowance, so include it)
        `TOTAL EMPLOYER COST` =
          `STATUTORY WAGE` +
          `ATTENDANCE ALLOWANCE` +
          `ALLOWANCE` +
          `COMMISSION` +
          `EMPLOYER EPF` +
          `EMPLOYER SOCSO` +
          `EMPLOYER EIS`
      ) %>%
      ungroup() %>%
      mutate(
        # ---- Nett pay after statutory deductions + tax (based on STATUTORY WAGE)
        `NETT PAY` =
          `STATUTORY WAGE` -
          `EMPLOYEE EPF` -
          `EMPLOYEE SOCSO` -
          `EMPLOYEE SKBBK` -
          `EMPLOYEE EIS` -
          `INCOME TAX`,

        # ---- Final pay: add attendance allowance at the end + transport - advances
        `FINAL PAY` =
          `NETT PAY` +
          `ATTENDANCE ALLOWANCE` +
          `ALLOWANCE` +
          `COMMISSION` -
          `CASH ADVANCE COMPANY` -
          `CASH ADVANCE MANAGER`,

        ## adding total deductions for payslip
        `TOTAL DEDUCTIONS` =
          `EMPLOYEE EPF` +
          `EMPLOYEE SOCSO` +
          `EMPLOYEE SKBBK` +
          `EMPLOYEE EIS` +
          `INCOME TAX` +
          `CASH ADVANCE COMPANY` +
          `CASH ADVANCE MANAGER`
      ) %>%
      mutate(
        across(where(is.numeric), ~ round(.x, 2))
      ) %>%
      select(
        `STAFF NAME`,
        EMAIL,                     # ✅ REQUIRED
        `BANK NAME`,
        `ACCOUNT NUMBER`,
        `IDENTIFICATION CARD`,
        `MARITAL STATUS`,
        CHILDREN,
        `EMPLOYER EPF RATE`,
        `ANNUAL LEAVE`,
        ABSENCE,
        `MEDICAL LEAVE`,
        BASIC, `DAILY PAY`,
        `OT/HOUR`,
        SUNDAY,
        OT,
        OVERTIME,
        `NO PAY LEAVE`,
        `SUNDAY PAY`,
        `BASIC - NO PAY LEAVE`,
        `ATTENDANCE ALLOWANCE`,
        `ALLOWANCE`,
        `COMMISSION`,
        `GROSS SALARY`,
        `EMPLOYER EPF`,
        `EMPLOYEE EPF`,
        `EMPLOYER SOCSO`,
        `EMPLOYEE SOCSO`,
        `EMPLOYEE SKBBK`,
        `EMPLOYER EIS`,
        `EMPLOYEE EIS`,
        `INCOME TAX`,
        `NETT PAY`,
        `CASH ADVANCE COMPANY`,
        `CASH ADVANCE MANAGER`,
        `FINAL PAY`,
        `TOTAL EMPLOYER COST`,
        `TOTAL DEDUCTIONS`
      )
  })

  output$final_tbl <- renderTable(payroll())

  output$download_sample <- downloadHandler(
    filename = "sample_payroll.xlsx",
    content = function(file) {
      openxlsx::write.xlsx(sample_data, file, overwrite = TRUE)
    },
    contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  )

  output$download_csv <- downloadHandler(
    filename = "final_payroll.csv",
    content = function(file) write.csv(payroll(), file, row.names = FALSE)
  )

  output$download_excel <- downloadHandler(
    filename = "final_payroll.xlsx",
    content = function(file) {
      openxlsx::write.xlsx(payroll(), file, overwrite = TRUE)
    },
    contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  )

  output$download_payslips <- downloadHandler(
    filename = function() paste0("Payslips_", input$pay_month, ".zip"),
    content = function(file) {

      tmp_dir <- tempfile("payslips_")
      dir.create(tmp_dir)

      df <- payroll()

      for (i in seq_len(nrow(df))) {
        emp <- df[i, ]

        wb <- openxlsx::loadWorkbook("employeeslip.xlsx")
        sheet <- "Template"  # must match your template sheet name

        write_one_payslip(
          wb        = wb,
          sheet     = sheet,
          emp       = emp,
          pay_month = input$pay_month,
          pay_date  = input$pay_date
        )

        safe_name <- gsub("[^[:alnum:] _-]", "", emp$`STAFF NAME`)
        out_xlsx  <- file.path(
          tmp_dir,
          paste0(safe_name, "_", input$pay_month, ".xlsx")
        )

        openxlsx::saveWorkbook(wb, out_xlsx, overwrite = TRUE)
      }

      zip::zipr(zipfile = file, files = list.files(tmp_dir, full.names = TRUE))
    },
    contentType = "application/zip"
  )

  bank_summary <- reactive({
    payroll() %>%
      transmute(
        `NAME` = `STAFF NAME`,
        `Bank` = `BANK NAME`,
        `Account Number` = `ACCOUNT NUMBER`,
        `Total (RM)` = round(`FINAL PAY`, 2)
      )
  })

  email_status <- reactiveVal("")

  output$email_status <- renderText({
    email_status()
  })

  observeEvent(input$email_all, {

    df <- payroll()
    tmp_dir <- tempfile("email_")
    dir.create(tmp_dir)

    sent <- 0
    skipped <- 0
    failed <- character(0)

    email_status("Generating and emailing payslips...")

    for (i in seq_len(nrow(df))) {

      emp <- df[i, , drop = FALSE]

      if (is.na(emp$EMAIL[[1]]) || emp$EMAIL[[1]] == "") {
        skipped <- skipped + 1
        next
      }

      tryCatch({
        files <- generate_payslip_files(
          emp       = emp,
          pay_month = input$pay_month,
          pay_date  = input$pay_date,
          tmp_dir   = tmp_dir
        )

        email <- compose_email(
          body = md(paste0(
            "Dear ", emp$`STAFF NAME`[[1]], ",\n\n",
            "Attached is your **password-protected payslip** for **",
            input$pay_month, "**.\n\n",
            "🔐 Password: **last 4 digits of your IC number**\n\n",
            "Regards,\n Payroll Team"
          ))
        ) %>%
          add_attachment(files$pdf)

        smtp_send(
          email,
          to = emp$EMAIL[[1]],
          from = "juaragemilang@gmail.com",
          subject = paste0("Payslip \u2013 ", input$pay_month),
          credentials = creds_file("~/.gmail_juaragemilang_creds")
        )

        sent <- sent + 1
      }, error = function(e) {
        failed <<- c(failed, paste(emp$`STAFF NAME`[[1]], "-", e$message))
      })
    }

    msg <- paste0(
      "Done.\nSent: ", sent,
      "\nSkipped (no email): ", skipped,
      "\nFailed: ", length(failed)
    )

    if (length(failed) > 0) {
      msg <- paste0(msg, "\n\n", paste(failed, collapse = "\n"))
    }

    email_status(msg)
  })



  output$bank_tbl <- renderTable({
    bank_summary()
  }, striped = TRUE, bordered = TRUE, spacing = "s")


  output$download_bank_csv <- downloadHandler(
    filename = function() {
      paste0("bank_transfer_summary_", input$pay_month, ".csv")
    },
    content = function(file) {
      write.csv(bank_summary(), file, row.names = FALSE)
    }
  )

  output$download_bank_excel <- downloadHandler(
    filename = function() {
      paste0("bank_transfer_summary_", input$pay_month, ".xlsx")
    },
    content = function(file) {
      openxlsx::write.xlsx(
        bank_summary(),
        file,
        overwrite = TRUE
      )
    },
    contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  )

}

shinyApp(ui, server)
