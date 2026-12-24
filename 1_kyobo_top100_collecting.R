# =============================================================
# 1번: 교보문고 만화 Top100 통합 수집기 v2 — R판 (목요일 기준일 · 구글 드라이브판)
#  (코랩 파이썬 노트북 kyobo_top100_integrated_colab_v2.ipynb 를 R로 옮김. 수집·검증 규칙은 같음)
#
#  - 대상: 교보문고 온라인 일간 / 국내도서 / 만화(47) 1~100위 + 각 책의 상세정보
#  - 기준일 = 한국시간 목요일. 매주 목요일에 이 파일을 먼저 실행하고, 이어서 2번(아마존)을 실행합니다.
#      순위(목록)는 기준일 당일에만 받습니다. 책 상세정보는 금~월요일에 이어 받아도 됩니다.
#  - 저장 (구글 드라이브 Comic_DB):
#      진행 상태: kyobo/kyobo_rds/kyobo_top100_YYMMDD.rds   (1권마다 내 컴퓨터 사본, 10권마다 드라이브)
#      다 받으면: kyobo/kyobo_rawdata/kyobo_top100_YYMMDD.xlsx (그 주 원자료)
#                 kyobo/kyobo_rawdata/kyobo_top100_panel.xlsx  (모든 주차를 쌓은 누적 패널)
#      YYMMDD = 기준일(그 주 목요일). 다음 날 이어받아도 같은 이름을 씁니다.
#  - 실행할 때마다 이 기준일의 자료를 확인합니다:
#      같은 기준일 엑셀이 정상적으로 열리고 완성 자료면 → 이미 완료 (5일이 지났어도 다시 받지 않음)
#      완성된 RDS만 있고 엑셀이 없으면 → 엑셀만 다시 만듦
#      미완성 RDS가 있으면 → 이어서 수집 (목요일로부터 NEW_WAVE_DAYS일이 지나면 BASE_DATE를 직접 지정해야 함)
#  - 교보문고가 접근을 막으면 진행 상황을 저장하고 이유를 표시한 뒤 멈춥니다 → 기다리지 말고 2번을 실행하세요.
#  - 순위 검증 결과(COMPLETE/UNCONFIRMED/PARTIAL)는 마지막 출력과 진행 상태 RDS(manifest의 ranking_status)에 남습니다.
#  - 재검증 지연만 발생한 경우 최초 목록이 온전하면 상세 수집을 계속합니다.
#    미확인 페이지는 RDS와 엑셀, 패널에 표시합니다. 실제 불일치나 접근 제한 시 중단합니다.
#  - 드라이브 저장에 실패하면 '완료'로 표시하지 않고, 내 컴퓨터 사본(LOCAL_DIR)과 오류 기록을 남깁니다.
#  - 필요한 것: 크롬(없으면 엣지). R 패키지는 없으면 자동 설치. 처음 한 번 크롬에서 구글 로그인(GOOGLE_EMAIL 계정, 'Google Drive' 항목 체크).
#  - 엑셀에는 data 시트(정제·통합 원자료) 하나만 저장합니다. 목록·상세 출처별 원자료, 순위 검증 결과,
#    상세 성공 수, 오류 기록은 진행 상태 RDS(kyobo_rds)에 그대로 남습니다.
# =============================================================

# 0. 패키지 ----------------------------------------------------
pkgs <- c("chromote", "xml2", "jsonlite", "writexl", "readxl", "dplyr", "googledrive", "httpuv", "processx")
new <- pkgs[!vapply(pkgs, requireNamespace, logical(1), quietly = TRUE)]
if (!"chromote" %in% new && utils::packageVersion("chromote") < "0.4.0") new <- c(new, "chromote")
if (length(new)) {
  if (isTRUE(getOption("kyobo.no_autorun"))) stop("필요한 패키지: ", paste(new, collapse = ", "))
  install.packages(unique(new))
}

VERSION <- "2026.12.24.2-R"   # 파이썬판 2026.11.26.1 을 옮긴 R판 (구글 드라이브·목요일 기준일판, 엑셀은 data 시트만)

# 1. 설정 ------------------------------------------------------
# ★ 구글 드라이브 (1·2·3번 코드 모두 같게)
DRIVE_FOLDER_ID  <- "1RxL4VohlpPH1H0zlUNqZpVZdvC4i0XoZ"   # 내 드라이브 / Comic_DB 폴더 (폴더 주소 끝의 ID)
GOOGLE_EMAIL     <- "msiskku.ai@gmail.com"   # Comic_DB 소유 계정. 이 계정으로 로그인합니다 (다른 계정을 쓰려면 여기만 바꾸기)
DRIVE_LOCAL_PATH <- NULL   # 보통 NULL. 구글 드라이브 데스크톱 앱 폴더로 쓰려면 그 안의 Comic_DB 경로. 예) "G:/내 드라이브/Comic_DB"
# 내 컴퓨터 사본·오류 기록·상품 원문(raw)을 두는 곳  (윈도우: C:/Users/사용자/Comic_DB_local)
LOCAL_DIR        <- file.path(if (nzchar(Sys.getenv("USERPROFILE"))) Sys.getenv("USERPROFILE") else path.expand("~"), "Comic_DB_local")

# ★ 기준일 = 한국시간 목요일
#   "auto" (기본): 목요일에 실행하면 그날이 기준일 → 새 주차를 순위부터 받습니다.
#     - 금~월요일에 실행하면 지난 목요일 주차를 이어서 받습니다 (순위는 다시 받지 않고 남은 상세정보만)
#     - 목요일로부터 NEW_WAVE_DAYS일이 지난 화·수요일에는 자동으로 이어받지 않습니다 (다음 목요일에 새 주차)
#   날짜를 직접 쓰면 그 목요일 주차를 이어받음: 예) BASE_DATE <- "2026-12-10"   (다 받은 뒤에는 "auto"로 되돌려 두세요)
BASE_DATE     <- "auto"
NEW_WAVE_DAYS <- 5

# source() 또는 Rscript 실행 시 같은 버전의 파일을 재검증 전용 R 세션에서 읽습니다.
kyobo_script <- function() {
  sources <- unlist(lapply(sys.frames(), function(f) f[["ofile"]]), use.names = FALSE)
  arg <- grep("^--file=", commandArgs(FALSE), value = TRUE)
  candidates <- c(rev(sources), sub("^--file=", "", arg), "1_kyobo_top100_collecting.R")
  matches <- candidates[basename(candidates) == "1_kyobo_top100_collecting.R" & file.exists(candidates)]
  if (length(matches)) normalizePath(matches[1L], winslash = "/") else NULL
}

CFG <- list(
  recheck_script   = kyobo_script(),
  recheck_seconds  = 60,     # 재검증 한 페이지의 시도당 최대 대기 시간(초)
  top_n            = 100,    # 1~100위 (처음 시험 삼아 돌릴 때는 20 → 파일 이름도 kyobo_top20_… 으로 따로 저장)
  collect_details  = TRUE,   # 책 상세정보까지 받기
  delay_seconds    = 2.5,    # 요청 사이 쉬는 시간(초). 1.5 이상
  verify_all_pages = TRUE,   # 목록을 다 받은 뒤 모든 페이지를 한 번 더 확인 (그사이 순위가 바뀌었는지)
  save_raw_html    = TRUE,   # 상품 페이지 원문(gzip)을 내 컴퓨터 LOCAL_DIR/kyobo/work/…/raw 에 보관
  max_detail_tries = 3,      # 상세정보가 계속 실패하는 책은 이만큼 실행해 본 뒤 '받을 수 없음'으로 두고 완료 처리
  drive_sync_every = 10,     # 책 상세정보를 이만큼 받을 때마다 진행 상태를 드라이브에 저장 (내 컴퓨터 사본은 1권마다)
  browser_executable = NULL, # 크롬/엣지 실행 파일 경로 (보통 비워 두면 자동으로 찾음)
  list_url         = "https://store.kyobobook.co.kr/bestseller/online/daily/domestic/47",
  per_page         = 20,
  timeout_ms       = 60000,
  attempts         = 2
)

now_kst   <- function() format(Sys.time(), "%Y-%m-%dT%H:%M:%S+09:00", tz = "Asia/Seoul")
today_kst <- function() format(Sys.time(), "%Y-%m-%d", tz = "Asia/Seoul")

# 결과 파일 이름: kyobo_top100_YYMMDD (YYMMDD = 기준일인 그 주 목요일)
output_stem <- function(config, base) sprintf("kyobo_top%d_%s", as.integer(config$top_n), format(base, "%y%m%d"))

# 2. 구글 드라이브 · 기준일 · 누적 패널 (1·2·3번 공통) ----------------------
# =============================================================
# [공통] 구글 드라이브 · 기준일(목요일) · 누적 패널
#   1·2·3번 코드에 똑같은 내용이 들어 있습니다. 고칠 때는 세 파일을 함께 고치세요.
# =============================================================
`%||%` <- function(a, b) if (is.null(a)) b else a
KST <- "Asia/Seoul"
kst_today <- function() as.Date(format(Sys.time(), "%Y-%m-%d", tz = KST))
kst_now   <- function() format(Sys.time(), "%Y-%m-%d %H:%M:%S", tz = KST)
wday_num  <- function(d) as.POSIXlt(d)$wday                       # 0 = 일요일 … 4 = 목요일
wday_ko   <- function(d) c("일", "월", "화", "수", "목", "금", "토")[wday_num(d) + 1]
yymmdd    <- function(d) format(d, "%y%m%d")
kst_date_of <- function(t) as.Date(format(t, "%Y-%m-%d", tz = KST))

# 드라이브 안의 폴더 (Comic_DB 아래)
REL <- list(kyobo_rds = "kyobo/kyobo_rds", kyobo_raw = "kyobo/kyobo_rawdata",
            amazon_rds = "amazon/amazon_rds", amazon_raw = "amazon/amazon_rawdata",
            amazon_html = "amazon/check_missing_HTML")

# ---- 기준일(대상 목요일, 한국시간) ----------------------------------------------
#  "auto": 오늘이 목요일이면 오늘. 금~월(목요일 뒤 5일 미만)이면 지난 목요일 자료를 이어받음.
#          화·수(5일 이상 지남)는 자동으로 이어받지 않음 → 새 주차는 다음 목요일에 시작.
#  날짜 지정(예: "2026-12-10"): 그 목요일의 RDS를 읽어 이어받음 (5일이 지난 주차를 마저 받을 때).
resolve_base_date <- function(base_date = "auto", new_wave_days = 5) {
  today <- kst_today()
  if (!is.null(base_date) && !identical(base_date, "auto")) {
    d <- tryCatch(as.Date(base_date), error = function(e) as.Date(NA))
    if (is.na(d)) stop("BASE_DATE 형식이 잘못되었습니다 (예: \"2026-12-10\"): ", base_date, call. = FALSE)
    if (wday_num(d) != 4) stop("BASE_DATE는 목요일이어야 합니다: ", format(d), call. = FALSE)
    if (d > today) stop("BASE_DATE가 오늘(한국시간)보다 뒤입니다: ", format(d), call. = FALSE)
    return(list(date = d, auto = FALSE, expired = FALSE))
  }
  if (wday_num(today) == 4) return(list(date = today, auto = TRUE, expired = FALSE))
  thu <- today - ((wday_num(today) - 4) %% 7)
  list(date = thu, auto = TRUE, expired = as.numeric(today - thu) >= new_wave_days)
}
# 실시간 순위는 기준일(목요일) 당일에만 수집 — 금요일 순위로 목요일 자료를 채우지 않음
live_ok <- function(base) identical(kst_today(), base)
# 목요일인데 BASE_DATE가 지난 주차로 지정되어 있으면 확인 (오늘 새 순위를 먼저 받아야 하므로)
check_old_base <- function(bd) {
  if (bd$auto || wday_num(kst_today()) != 4 || bd$date >= kst_today()) return(invisible(TRUE))
  cat(sprintf("※ 오늘은 목요일인데 BASE_DATE가 지난 주차(%s)로 지정되어 있습니다.\n   오늘 새 순위를 받으려면 BASE_DATE <- \"auto\" 로 바꿔 실행하세요.\n",
              format(bd$date)))
  if (interactive() && !tolower(trimws(readline("   그래도 지난 주차를 이어서 받으려면 y 입력 후 Enter: "))) %in% c("y", "yes", "ㅛ"))
    stop("중단했습니다. BASE_DATE <- \"auto\" 로 바꿔 다시 실행하세요.", call. = FALSE)
  invisible(TRUE)
}

# ---- 구글 드라이브 읽기·쓰기 ------------------------------------------------------
#  드라이브가 원본, 내 컴퓨터 LOCAL_DIR 에는 사본을 둡니다.
#  드라이브 저장에 실패하면 사본과 오류 기록을 남기고, 같은 컴퓨터에서 다시 실행할 때 먼저 올립니다.
DRV <- new.env()
DRV$failed <- character(); DRV$conflict <- character(); DRV$folders <- list(); DRV$off <- FALSE

# 구글 로그인 + Comic_DB 폴더 확인
#  - GOOGLE_EMAIL 계정으로 로그인합니다. 저장된 로그인이 있으면 창 없이 바로 넘어가고,
#    없으면 크롬에 그 계정이 미리 골라진 로그인 창이 열립니다 (처음 한 번).
#  - 다른 계정으로 로그인됐거나, 허용 화면에서 구글 드라이브 항목을 체크하지 않아 권한이 없으면
#    저장된 로그인을 버리고 브라우저에서 한 번 더 로그인합니다.
#  - 그래도 안 되면 로그인한 계정과 실제 오류를 보여 주고 멈춥니다.
drive_connect <- function(off = FALSE) {
  dir.create(LOCAL_DIR, recursive = TRUE, showWarnings = FALSE)
  DRV$off <- isTRUE(off)
  if (DRV$off) { cat("시험 모드: 구글 드라이브에 올리지 않고 내 컴퓨터에만 저장합니다 →", LOCAL_DIR, "\n"); return(invisible(TRUE)) }
  if (!is.null(DRIVE_LOCAL_PATH)) {
    if (!dir.exists(DRIVE_LOCAL_PATH)) stop("DRIVE_LOCAL_PATH 폴더가 없습니다: ", DRIVE_LOCAL_PATH, call. = FALSE)
    cat("구글 드라이브(동기화 폴더):", DRIVE_LOCAL_PATH, "\n")
    return(invisible(TRUE))
  }
  options(googledrive_quiet = TRUE)
  want <- if (is.null(GOOGLE_EMAIL) || !nzchar(trimws(GOOGLE_EMAIL))) NULL else tolower(trimws(GOOGLE_EMAIL))
  acct <- want %||% "Comic_DB 권한이 있는 계정"
  guide <- sprintf(paste0("   크롬에 구글 로그인 창이 열리면: %s 선택 → 허용 화면에서 'Google Drive' 항목 체크 → 계속\n",
                          "   → 'Authentication complete'가 뜨면 창을 닫으세요. 창이 사라졌거나 멈춰 있으면 R에서 Esc 후 다시 실행.\n"), acct)
  if (!googledrive::drive_has_token())
    cat(sprintf("구글 로그인 확인 중… (크롬에 로그인 창이 열리면 %s 선택 → 'Google Drive' 항목 체크 → 계속)\n", acct))
  problem <- NULL; who <- NA_character_; msg <- ""
  for (k in 1:2) {
    if (k == 2) {                                         # 한 번 더: 저장된 로그인을 쓰지 않고 브라우저에서 새로
      cat("\n※ ", problem, "\n   → 브라우저에서 다시 로그인합니다.\n", guide, sep = "")
      googledrive::drive_auth(email = NA)
    } else if (is.null(want)) googledrive::drive_auth() else googledrive::drive_auth(email = want)
    who <- tryCatch(tolower(gargle::token_email(googledrive::drive_token())), error = function(e) NA_character_)
    if (!is.null(want) && !is.na(who) && who != want) {
      problem <- sprintf("다른 계정(%s)으로 로그인되었습니다. 이 코드는 %s 계정으로 Comic_DB에 들어갑니다.", who, want)
      next
    }
    base <- tryCatch(googledrive::drive_get(googledrive::as_id(DRIVE_FOLDER_ID)), error = function(e) e)
    if (!inherits(base, "error") && nrow(base)) {
      cat(sprintf("구글 드라이브 연결: %s → %s\n", if (is.na(who)) "(계정 확인 못 함)" else who, base$name[1]))
      if (link_edit_shared(base))
        cat("※ 참고: Comic_DB 폴더가 '링크가 있는 모든 사용자(편집자)'로 공유되어 있습니다.",
            "이 코드는 위 계정으로 들어가므로, 자료 보호를 위해 공유를 '제한됨'으로 돌려도 됩니다.\n")
      return(invisible(TRUE))
    }
    msg <- if (inherits(base, "error")) conditionMessage(base) else "폴더 정보가 비어 있음"
    if (grepl("insufficient", msg, ignore.case = TRUE) && grepl("scope", msg, ignore.case = TRUE)) {
      problem <- "로그인할 때 구글 드라이브 권한이 허용되지 않았습니다 (허용 화면의 'Google Drive' 항목이 체크되지 않음)."
      next
    }
    problem <- NULL
    break
  }
  if (!is.null(problem))
    stop(problem, "\n  크롬에서 ", acct, " 으로 로그인되어 있는지 확인하고, 허용 화면에서 'Google Drive' 항목을 체크한 뒤 다시 실행하세요.",
         call. = FALSE)
  why <- if (grepl("404|not ?found", msg, ignore.case = TRUE)) "이 계정에서 Comic_DB 폴더를 찾을 수 없습니다 (폴더 ID가 바뀌었거나, 이 계정에 공유되지 않은 폴더)"
         else if (grepl("403|forbidden|permission", msg, ignore.case = TRUE)) "이 계정에 Comic_DB 폴더 권한이 없습니다"
         else "구글 드라이브에 연결하지 못했습니다 (인터넷 연결을 확인하세요)"
  stop(sprintf("%s\n  로그인한 계정: %s\n  폴더 ID(DRIVE_FOLDER_ID): %s\n  원래 오류: %s", why,
               if (is.na(who)) "확인 못 함" else who, DRIVE_FOLDER_ID, msg), call. = FALSE)
}

# 폴더가 '링크가 있는 모든 사용자'에게 편집 권한으로 공유되어 있는지 (공유 정보를 못 읽으면 FALSE)
link_edit_shared <- function(base) {
  perms <- tryCatch(base$drive_resource[[1]]$permissions, error = function(e) NULL)
  any(vapply(perms %||% list(), function(p)
    identical(p$type, "anyone") && isTRUE(p$role %in% c("writer", "fileOrganizer", "organizer")), logical(1)))
}

# 오류나 Esc로 멈출 때 RStudio 디버거(Browse[1]>)가 열리지 않게, 안내만 보여 주고 끝냄
run_safely <- function(expr) {
  tryCatch(expr,
           interrupt = function(e) cat("\n멈췄습니다 (Esc). 다시 실행하면 저장된 데서 이어서 합니다.\n"),
           error = function(e) {
             cat("\n※ 멈췄습니다:", conditionMessage(e), "\n")
             invisible(NULL)
           })
}

drive_folder_id <- function(rel) {
  if (!is.null(DRV$folders[[rel]])) return(DRV$folders[[rel]])
  id <- DRIVE_FOLDER_ID
  for (part in strsplit(rel, "/", fixed = TRUE)[[1]]) {
    kids <- googledrive::drive_ls(googledrive::as_id(id), type = "folder")
    hit <- kids[kids$name == part, ]
    if (!nrow(hit)) {
      cat("구글 드라이브에 폴더를 만듭니다:", part, "\n")
      hit <- googledrive::drive_mkdir(part, path = googledrive::as_id(id))
    }
    id <- hit$id[1]
  }
  DRV$folders[[rel]] <- id
  id
}

parse_drive_time <- function(x) as.POSIXct(strptime(x, "%Y-%m-%dT%H:%M:%OS", tz = "UTC"))
EMPTY_LS <- data.frame(name = character(), id = character(), modified = as.POSIXct(character()),
                       md5 = character(), folder = logical(), stringsAsFactors = FALSE)

# 드라이브 폴더의 파일 목록: name, id, modified(수정 시각), md5, folder
remote_ls <- function(rel) {
  if (!is.null(DRIVE_LOCAL_PATH)) {
    d <- file.path(DRIVE_LOCAL_PATH, rel)
    if (!dir.exists(d)) return(EMPTY_LS)
    f <- list.files(d, full.names = TRUE, all.files = FALSE)
    if (!length(f)) return(EMPTY_LS)
    isdir <- dir.exists(f)
    md5 <- rep(NA_character_, length(f)); md5[!isdir] <- unname(tools::md5sum(f[!isdir]))
    return(data.frame(name = basename(f), id = f, modified = file.mtime(f), md5 = md5, folder = isdir,
                      stringsAsFactors = FALSE))
  }
  fid <- drive_folder_id(rel)
  x <- googledrive::drive_ls(googledrive::as_id(fid))
  if (!nrow(x)) return(EMPTY_LS)
  res <- x$drive_resource
  data.frame(name = x$name, id = x$id,
             modified = parse_drive_time(vapply(res, function(r) r$modifiedTime %||% NA_character_, "")),
             md5 = vapply(res, function(r) r$md5Checksum %||% NA_character_, ""),
             folder = vapply(res, function(r) identical(r$mimeType, "application/vnd.google-apps.folder"), logical(1)),
             stringsAsFactors = FALSE)
}

remote_download <- function(id, dest) {
  dir.create(dirname(dest), recursive = TRUE, showWarnings = FALSE)
  if (!is.null(DRIVE_LOCAL_PATH)) { if (!file.copy(id, dest, overwrite = TRUE)) stop("동기화 폴더에서 복사하지 못했습니다: ", id); return(invisible(TRUE)) }
  googledrive::drive_download(googledrive::as_id(id), path = dest, overwrite = TRUE)
  invisible(TRUE)
}

remote_upload <- function(src, rel, name, id = NULL) {
  if (!is.null(DRIVE_LOCAL_PATH)) {
    d <- file.path(DRIVE_LOCAL_PATH, rel); dir.create(d, recursive = TRUE, showWarnings = FALSE)
    dest <- file.path(d, name); tmp <- paste0(dest, ".uploading")
    if (!(file.copy(src, tmp, overwrite = TRUE) && file.rename(tmp, dest))) { unlink(tmp); stop("동기화 폴더에 쓰지 못했습니다: ", dest) }
    return(list(id = dest, md5 = unname(tools::md5sum(dest))))
  }
  f <- if (!is.null(id)) googledrive::drive_update(googledrive::as_id(id), media = src) else {
    fid <- drive_folder_id(rel)
    googledrive::drive_upload(src, path = googledrive::as_id(fid), name = name)
  }
  g <- googledrive::drive_get(googledrive::as_id(f$id[1]))            # 올라간 파일 다시 확인
  list(id = g$id[1], md5 = g$drive_resource[[1]]$md5Checksum %||% NA_character_)
}

local_file <- function(rel, name) file.path(LOCAL_DIR, rel, name)
sync_path  <- function(rel, name) file.path(LOCAL_DIR, rel, ".sync", paste0(name, ".rds"))
read_sync  <- function(rel, name) { p <- sync_path(rel, name); if (file.exists(p)) tryCatch(readRDS(p), error = function(e) list()) else list() }
write_sync <- function(rel, name, st) { p <- sync_path(rel, name); dir.create(dirname(p), recursive = TRUE, showWarnings = FALSE); saveRDS(st, p) }
md5_of     <- function(p) unname(tools::md5sum(p))
is_pending <- function(rel, name) isTRUE(read_sync(rel, name)$pending)   # 드라이브에 못 올린 사본이 있는지

remote_find <- function(rel, name) {
  x <- remote_ls(rel); x <- x[x$name == name & !x$folder, , drop = FALSE]
  if (nrow(x) > 1 && isTRUE(getOption("kyobo.strict_drive")))
    stop("같은 이름의 드라이브 파일이 여러 개입니다. 덮어쓰지 않습니다 - ", name)
  if (nrow(x) > 1) {
    cat(sprintf("※ 드라이브 %s 에 같은 이름 파일이 %d개 있습니다 → 가장 최근 것을 씁니다: %s\n", rel, nrow(x), name))
    x <- x[order(x$modified, decreasing = TRUE), , drop = FALSE]
  }
  if (nrow(x)) x[1, , drop = FALSE] else NULL
}

# 드라이브의 최신 파일을 내 컴퓨터 사본으로 받아 그 경로를 돌려줌 (드라이브에 없으면 NULL)
pull <- function(rel, name) {
  lp <- local_file(rel, name)
  if (DRV$off) return(if (file.exists(lp)) lp else NULL)
  st <- read_sync(rel, name)
  remote <- remote_find(rel, name)
  if (isTRUE(st$pending) && file.exists(lp)) {           # 지난번에 드라이브에 못 올린 사본
    if (is.null(remote) || remote$md5 %in% c(st$remote_md5, st$tried)) {
      cat("지난번에 구글 드라이브에 못 올린 사본이 있어 먼저 올립니다:", name, "\n")
      push(rel, name)
      return(lp)
    }
    bk <- sub("(\\.[A-Za-z0-9]+)$", paste0("_local_", format(Sys.time(), "%Y%m%d_%H%M%S"), "\\1"), lp)
    file.rename(lp, bk); write_sync(rel, name, list())
    cat(sprintf("※ 드라이브의 %s 가 다른 곳에서 더 새로 저장되어 그것을 씁니다. 못 올렸던 내 사본은 %s 로 남겨 둡니다.\n", name, bk))
  }
  if (is.null(remote)) return(NULL)
  if (isTRUE(getOption("kyobo.strict_drive")) && (length(remote$md5) != 1L || is.na(remote$md5)))
    stop("원격 파일 체크섬이 없습니다 - ", name)
  if (!(file.exists(lp) && identical(md5_of(lp), remote$md5))) remote_download(remote$id, lp)
  if (isTRUE(getOption("kyobo.strict_drive")) && !identical(md5_of(lp), remote$md5))
    stop("다운로드 검증 실패 - ", name)
  write_sync(rel, name, list(id = remote$id, remote_md5 = remote$md5, pending = FALSE))
  lp
}

# 내 컴퓨터 사본을 드라이브에 저장(같은 이름이면 덮어써서 갱신). 성공하면 TRUE
#  guard = TRUE (진행 상태 RDS): 이번 실행 중에 드라이브 파일이 다른 곳(다른 PC, 3번 코드)에서 바뀌었으면 덮어쓰지 않음
push <- function(rel, name, guard = FALSE) {
  lp <- local_file(rel, name)
  if (DRV$off) return(TRUE)
  st <- read_sync(rel, name)
  tried <- FALSE; mine <- NA_character_
  res <- tryCatch({
    if (!file.exists(lp)) stop("내 컴퓨터 사본이 없습니다: ", lp)
    mine <- md5_of(lp)
    remote <- remote_find(rel, name)
    if (guard && !is.null(remote) && !(remote$md5 %in% c(st$remote_md5, st$tried, mine))) {
      DRV$conflict <- unique(c(DRV$conflict, file.path(rel, name)))
      stop("실행하는 동안 드라이브의 이 파일이 다른 곳(다른 PC나 3번 코드)에서 바뀌어 덮어쓰지 않았습니다")
    }
    if (!is.null(remote) && identical(remote$md5, mine)) {
      list(id = remote$id, md5 = mine)                     # 드라이브에 이미 같은 내용이 있음
    } else {
      tried <- TRUE
      up <- remote_upload(lp, rel, name, if (!is.null(remote)) remote$id else NULL)
      if (is.na(up$md5) || !identical(up$md5, mine)) stop("드라이브에 올라간 파일이 내 사본과 다릅니다(확인 실패)")
      up
    }
  }, error = function(e) e)
  if (inherits(res, "error")) {
    msg <- conditionMessage(res)
    st$pending <- TRUE; st$error <- msg; st$failed_at <- kst_now()
    if (tried && !is.na(mine)) st$tried <- utils::tail(unique(c(st$tried, mine)), 20)
    write_sync(rel, name, st)
    first <- !(file.path(rel, name) %in% DRV$failed)          # 같은 파일은 처음 실패할 때만 자세히 표시
    DRV$failed <- unique(c(DRV$failed, file.path(rel, name)))
    cat(sprintf("[%s] %s/%s 저장 실패: %s\n", kst_now(), rel, name, msg),
        file = file.path(LOCAL_DIR, "drive_errors.log"), append = TRUE)
    if (first) cat(sprintf("※ 구글 드라이브 저장 실패: %s/%s\n   오류: %s\n   내 컴퓨터 사본(복구용): %s\n   (계속 진행하면서 다음 저장 때 다시 올려 봅니다)\n",
                           rel, name, msg, lp))
    return(FALSE)
  }
  write_sync(rel, name, list(id = res$id, remote_md5 = res$md5, pending = FALSE))
  DRV$failed <- setdiff(DRV$failed, file.path(rel, name))
  TRUE
}

# 지난 실행에서 드라이브에 못 올린 사본이 있으면 먼저 올림 (그사이 드라이브 쪽이 바뀌었으면 드라이브 것을 씀)
flush_pending <- function(rels) {
  if (DRV$off) return(invisible(TRUE))
  for (rel in rels) for (f in list.files(file.path(LOCAL_DIR, rel, ".sync"), pattern = "\\.rds$")) {
    name <- sub("\\.rds$", "", f)
    if (is_pending(rel, name) && file.exists(local_file(rel, name))) tryCatch(pull(rel, name), error = function(e) NULL)
  }
  invisible(TRUE)
}

# 실행 끝에 드라이브 저장 실패가 남아 있으면 알리고 FALSE (→ '완료'로 표시하지 않음)
drive_report <- function() {
  if (!length(DRV$failed)) return(TRUE)
  cat(sprintf("\n※※ 구글 드라이브 저장 실패 %d건 → 이번 실행은 '완료'로 표시하지 않습니다.\n", length(DRV$failed)))
  for (f in DRV$failed) cat("   -", f, "  (내 컴퓨터 사본:", file.path(LOCAL_DIR, f), ")\n")
  if (length(DRV$conflict))
    cat("   다른 곳에서 바뀐 파일은 덮어쓰지 않았습니다. 이 코드를 다시 실행하면 드라이브의 최신 파일을 받아 이어서 하고,\n",
        "  이번 실행의 내 사본은 이름 끝에 _local_날짜 를 붙여 LOCAL_DIR에 남겨 둡니다.\n")
  if (length(setdiff(DRV$failed, DRV$conflict)))
    cat("   인터넷·로그인 상태를 확인하고 같은 컴퓨터에서 이 코드를 다시 실행하면, 못 올린 사본을 먼저 올립니다.\n")
  cat("   오류 기록:", file.path(LOCAL_DIR, "drive_errors.log"), "\n")
  FALSE
}

# ---- 엑셀 읽기와 누적 패널 ----------------------------------------------------------
read_sheet <- function(path, sheet)
  as.data.frame(readxl::read_excel(path, sheet = sheet, guess_max = 100000, .name_repair = "minimal"),
                stringsAsFactors = FALSE)
xlsx_rows <- function(path, sheet = "data")                       # 열리면 행 수, 못 열면 NA
  tryCatch(nrow(read_sheet(path, sheet)), error = function(e) NA_integer_)
to_chr <- function(v) {
  if (is.character(v)) return(v)
  if (inherits(v, "POSIXt")) return(format(v, "%Y-%m-%d %H:%M:%S"))
  if (inherits(v, "Date")) return(format(v))
  if (is.numeric(v)) return(vapply(v, function(x) if (is.na(x)) NA_character_ else format(x, scientific = FALSE, digits = 15, trim = TRUE), ""))
  if (is.logical(v)) return(ifelse(is.na(v), NA_character_, ifelse(v, "TRUE", "FALSE")))
  as.character(v)
}
# 주차별 표를 이어 붙임 (같은 열의 형식이 주차마다 다르면 글자로 맞춤)
bind_weeks <- function(dfs) {
  dfs <- Filter(function(d) is.data.frame(d) && nrow(d) > 0, dfs)
  if (!length(dfs)) return(NULL)
  for (k in unique(unlist(lapply(dfs, names)))) {
    kinds <- unique(unlist(lapply(dfs, function(d) if (k %in% names(d) && !all(is.na(d[[k]]))) class(d[[k]])[1])))
    if (length(setdiff(kinds, c("numeric", "integer"))) > 0 && length(kinds) > 1)
      dfs <- lapply(dfs, function(d) { if (k %in% names(d)) d[[k]] <- to_chr(d[[k]]); d })
  }
  as.data.frame(dplyr::bind_rows(dfs), stringsAsFactors = FALSE)
}

# 누적 패널 갱신: 드라이브의 주차 엑셀 중 패널에 없거나 패널보다 새로 저장된 주차만 (다시) 넣음
#  → 기존 주차는 그대로 두고, 같은 기준일을 다시 실행해도 그 주차가 두 번 붙지 않음.
#  → 주차 엑셀 저장은 됐는데 패널 갱신만 실패했으면, 다음 실행 때 주차 엑셀을 읽어 패널을 복구.
update_panel <- function(rel, weekly_re, panel_name, week_col, week_of_name, prep, summarize) {
  if (DRV$off) return(invisible(TRUE))
  files <- tryCatch(remote_ls(rel), error = function(e) NULL)
  if (is.null(files)) { cat("※ 누적 패널 확인 실패: 드라이브 목록을 읽지 못했습니다 (다음 실행 때 다시 시도)\n"); return(invisible(FALSE)) }
  wk <- files[grepl(weekly_re, files$name) & !files$folder, , drop = FALSE]
  if (!nrow(wk)) return(invisible(TRUE))
  wk$week <- vapply(wk$name, week_of_name, "")
  pn <- files[files$name == panel_name & !files$folder, , drop = FALSE]
  old <- NULL
  if (nrow(pn)) {
    pp <- tryCatch(pull(rel, panel_name), error = function(e) NULL)
    if (is.null(pp)) { cat("※ 누적 패널을 내려받지 못했습니다 → 다음 실행 때 다시 갱신합니다.\n"); return(invisible(FALSE)) }
    old <- tryCatch(read_sheet(pp, "panel"), error = function(e) NULL)
    if (is.null(old)) cat("※ 기존 누적 패널을 열 수 없어 드라이브의 주차 엑셀들로 다시 만듭니다.\n")
  }
  if (!is.null(old) && week_col %in% names(old)) {
    old[[week_col]] <- to_chr(old[[week_col]])
    need <- wk[wk$modified > max(pn$modified) | !(wk$week %in% old[[week_col]]), , drop = FALSE]
  } else {
    old <- NULL; need <- wk
  }
  if (!nrow(need)) return(invisible(TRUE))
  adds <- list()
  for (i in seq_len(nrow(need))) {
    lp <- tryCatch(pull(rel, need$name[i]), error = function(e) NULL)
    d <- if (is.null(lp)) NULL else tryCatch(read_sheet(lp, "data"), error = function(e) NULL)
    if (is.null(d) || !nrow(d)) { cat("※ 주차 엑셀을 열 수 없어 패널에 넣지 못했습니다:", need$name[i], "\n"); next }
    adds[[length(adds) + 1]] <- prep(d, need$week[i])
  }
  if (!length(adds)) return(invisible(FALSE))
  added <- unique(unlist(lapply(adds, function(d) as.character(d[[week_col]]))))
  if (!is.null(old)) old <- old[!(old[[week_col]] %in% added), , drop = FALSE]
  panel <- bind_weeks(c(list(old), adds))
  panel <- panel[order(as.character(panel[[week_col]]), method = "radix"), , drop = FALSE]
  lp <- local_file(rel, panel_name); dir.create(dirname(lp), recursive = TRUE, showWarnings = FALSE)
  w <- tryCatch({ writexl::write_xlsx(list(panel = panel, summary = summarize(panel)), lp); TRUE },
                error = function(e) { cat("※ 누적 패널 파일을 쓰지 못했습니다:", conditionMessage(e), "\n"); FALSE })
  ok <- w && push(rel, panel_name, guard = TRUE)
  cat(sprintf("[누적 패널] %s: %s 반영 → 총 %d주차 %d행%s\n", panel_name, paste(sort(added), collapse = ", "),
              length(unique(panel[[week_col]])), nrow(panel), if (ok) "" else "  (저장 실패 → 다음 실행 때 다시 갱신)"))
  invisible(ok)
}

# 3. 해석 함수 (네트워크 요청 없음) ---------------------------------------------
#  교보 목록 API + 공개 상품 HTML의 순수 파서. 파이썬판의 같은 이름 함수를 그대로 옮겼습니다.
#  값의 출처를 분리하고, 순위/평가/시리즈의 의미가 다른 값을 조용히 합치지 않습니다.

DETAIL_URL <- "https://product.kyobobook.co.kr/detail/%s"
HTML_OPTS  <- c("RECOVER", "NOERROR", "NOWARNING", "NONET")   # 파이썬 lxml처럼 공백 글자 마디도 보존
EMPTY_DICT <- setNames(list(), character(0))
WS_CLASS   <- "[\\s\\p{Z}\\x{1c}-\\x{1f}\\x{85}]"              # 파이썬 str.strip()이 지우는 공백

`%||%` <- function(a, b) if (is.null(a)) b else a
is_dict <- function(v) is.list(v) && !is.null(names(v))
as_dict <- function(v) if (is_dict(v)) v else EMPTY_DICT                    # 파이썬 _dict
as_arr  <- function(v) if (is.list(v) && is.null(names(v))) v else list()  # 파이썬 _list
dget    <- function(d, key) if (is_dict(d)) d[[key]] else NULL             # 파이썬 dict.get
# 파이썬 참/거짓 판정 (빈 문자열·0·빈 목록은 거짓)
truthy <- function(v) {
  if (is.null(v) || length(v) == 0) return(FALSE)
  if (is.list(v)) return(TRUE)
  v <- v[1]
  if (is.na(v)) return(FALSE)
  if (is.logical(v)) return(v)
  if (is.numeric(v)) return(v != 0)
  nzchar(v)
}
# 목록에 NULL 값을 지우지 않고 넣기 (R의 x[[k]] <- NULL 은 항목을 지워 버림)
set_field <- function(x, key, value) { x[key] <- list(value); x }
py_strip <- function(x) gsub(paste0("^", WS_CLASS, "+|", WS_CLASS, "+$"), "", x, perl = TRUE)
# 파이썬 str()처럼 값 하나를 글자로 (큰 정수가 1e+12처럼 바뀌지 않게)
py_str <- function(v) {
  v <- v[[1]]
  if (is.logical(v)) return(if (isTRUE(v)) "True" else if (isFALSE(v)) "False" else "None")
  if (is.numeric(v)) {
    if (is.integer(v)) return(as.character(v))
    if (is.finite(v) && v == round(v) && abs(v) < 1e15) return(sprintf("%.0f", v))
    return(format(v, digits = 15))
  }
  as.character(v)
}
rx1 <- function(x, pattern) {                                     # 첫 일치의 묶음들 (없으면 NULL)
  m <- regmatches(x, regexec(pattern, x, perl = TRUE))[[1]]
  if (length(m)) m else NULL
}
before_first <- function(s, sep) { i <- regexpr(sep, s, fixed = TRUE); if (i < 0) s else substr(s, 1, i - 1) }
py_error <- function(cls, msg) structure(class = c(cls, "error", "condition"), list(message = msg, call = NULL))

json_text <- function(value) {
  if (is.null(value)) return("null")
  blank <- is_dict(value) && any(names(value) == "")          # 빈 열 이름("")도 파이썬처럼 그대로
  if (blank) names(value)[names(value) == ""] <- "__KY_EMPTY_KEY__"
  s <- as.character(jsonlite::toJSON(value, auto_unbox = TRUE, null = "null", na = "null", digits = NA, force = TRUE))
  if (blank) s <- gsub('"__KY_EMPTY_KEY__":', '"":', s, fixed = TRUE)
  s
}

text_value <- function(value) {
  if (is.null(value)) return(NULL)
  if (is.list(value)) s <- json_text(value) else {
    if (!length(value) || is.na(value[1])) return(NULL)
    if (is.character(value) && value[1] == "$undefined") return(NULL)
    s <- py_str(value)
  }
  s <- py_strip(s)
  if (nzchar(s)) s else NULL
}

# ---- HTML → 글자 (파이썬 html_text와 같은 규칙) --------------------------------
#  script/style/button/svg 속 글자는 빼고, 글자 덩어리마다 줄바꿈. 지운 요소 양옆 글자는 한 덩어리.
container_pieces <- function(container) {
  junk <- xml2::xml_find_all(container, ".//script | .//style | .//button | .//svg")
  if (length(junk)) xml2::xml_remove(junk)
  nodes <- xml2::xml_find_all(container, ".//text()")
  if (!length(nodes)) return(character())
  txt <- xml2::xml_text(nodes)
  prev_type <- xml2::xml_type(xml2::xml_find_first(nodes, "preceding-sibling::node()[1]"))
  joined <- !is.na(prev_type) & prev_type == "text"     # 바로 앞 형제가 글자 마디면 이어 붙임
  vapply(split(txt, cumsum(!joined)), paste, "", collapse = "", USE.NAMES = FALSE)
}
finish_text <- function(pieces) {
  pieces <- py_strip(pieces)
  out <- paste(pieces[nzchar(pieces)], collapse = "\n")
  out <- gsub("[\\t\\r\\f\\x0b ]+", " ", out, perl = TRUE)
  out <- py_strip(gsub("\\n{3,}", "\n\n", out, perl = TRUE))
  if (nzchar(out)) out else NULL
}
html_text_py <- function(value) {
  if (is.null(value)) return(NULL)
  if (is.list(value)) s <- json_text(value) else {
    if (!length(value) || is.na(value[1])) return(NULL)
    s <- py_str(value)
  }
  wrapped <- if (grepl("^\\s*<(?:html|!doctype)", s, perl = TRUE, ignore.case = TRUE)) s else
    paste0("<html><body>", s, "</body></html>")
  doc <- tryCatch(xml2::read_html(wrapped, options = HTML_OPTS), error = function(e) NULL)
  if (is.null(doc)) return(text_value(value))
  body <- xml2::xml_find_first(doc, "/html/body")
  if (inherits(body, "xml_missing")) return(text_value(value))
  finish_text(container_pieces(body))
}
# 파이썬 _section: 요소를 복사(바로 뒤 글자 포함)해 버튼·아이콘·스크립트를 지우고 글자만
node_text_py <- function(node) {
  tail <- xml2::xml_find_first(node, "following-sibling::node()[1][self::text()]")
  holder_doc <- xml2::read_html("<html><body><div></div></body></html>", options = HTML_OPTS)
  holder <- xml2::xml_find_first(holder_doc, "/html/body/div")
  xml2::xml_add_child(holder, node)                     # 원본은 그대로 두고 복사본으로 작업
  pieces <- container_pieces(holder)
  if (!inherits(tail, "xml_missing")) pieces <- c(pieces, xml2::xml_text(tail))
  finish_text(pieces)
}

number <- function(value, integer = FALSE, positive = FALSE) {
  if (is.null(value) || is.list(value) || !length(value) || is.logical(value) || is.na(value[1])) return(NULL)
  s <- gsub(",", "", py_strip(py_str(value)), fixed = TRUE)
  if (grepl("^\\$[0-9a-fA-F]+\\z", s, perl = TRUE)) return(NULL)        # 미해결 참조값($10 등)
  m <- regmatches(s, regexpr("-?\\d+(?:\\.\\d+)?", s, perl = TRUE))
  if (!length(m)) return(NULL)
  n <- as.numeric(m)
  if (positive && n <= 0) return(NULL)
  if (integer && n != floor(n)) return(NULL)
  n
}

exact_int <- function(value) {
  if (is.null(value) || is.list(value) || !length(value) || is.logical(value) || is.na(value[1])) return(NULL)
  if (is.double(value)) return(if (is.finite(value[1]) && value[1] == floor(value[1])) value[1] else NULL)
  s <- py_strip(py_str(value))
  if (grepl("^-?\\d+\\z", s, perl = TRUE)) as.numeric(s) else NULL
}

normalize_date <- function(value) {
  s <- if (!truthy(value) || is.list(value)) "" else py_strip(py_str(value))
  m <- rx1(s, "^(\\d{4})(\\d{2})(\\d{2})\\z") %||% rx1(s, "(\\d{4})\\D+(\\d{1,2})\\D+(\\d{1,2})")
  if (is.null(m)) return(NULL)
  y <- as.integer(m[2]); mo <- as.integer(m[3]); d <- as.integer(m[4])
  if (is.na(y) || y < 1) return(NULL)
  iso <- sprintf("%04d-%02d-%02d", y, mo, d)
  dt <- suppressWarnings(as.Date(iso, "%Y-%m-%d"))
  if (is.na(dt) || format(dt, "%Y-%m-%d") != iso) NULL else iso   # 2월 30일 같은 날짜는 버림
}

valid_isbn13 <- function(value) {
  if (is.list(value) || !truthy(value)) return(NULL)
  s <- gsub("(*UCP)[-\\s]", "", py_str(value), perl = TRUE)
  if (!grepl("^97[89]\\d{10}\\z", s, perl = TRUE)) return(NULL)
  d <- as.integer(strsplit(s, "", fixed = TRUE)[[1]])
  total <- sum(d[1:12] * rep(c(1L, 3L), 6))
  if ((10 - total %% 10) %% 10 == d[13]) s else NULL
}

# 교보 10점 척도. 평가 0건의 평점 0을 실제 최저평점으로 쓰지 않음
normalize_score <- function(score, count) {
  n <- number(score); cnt <- exact_int(count)
  if ((!is.null(cnt) && cnt == 0) || is.null(n) || !(n > 0 && n <= 10)) return(NULL)
  n
}

clean_description <- function(value) {
  if (is.null(value) || identical(value, "$undefined")) return(NULL)
  t <- html_text_py(value)
  if (is.null(t) || grepl("^\\$[A-Za-z@]?[0-9a-fA-F]+\\z", t, perl = TRUE)) return(NULL)
  if (grepl("(*UCP)(?s)교보문고에서\\s*추천하는.*상세\\s*내용", t, perl = TRUE)) return(NULL)
  if (grepl("(*UCP)^(?:책\\s*소개|상품\\s*소개|준비\\s*중|등록된\\s*내용이\\s*없습니다)[.!\\s]*\\z", t, perl = TRUE)) return(NULL)
  t
}

clean_toc <- function(value) {
  t <- html_text_py(value)
  if (is.null(t)) return(NULL)
  t <- py_strip(sub("(*UCP)^목차\\s*", "", t, perl = TRUE))
  if (!nzchar(t) || grepl("(*UCP)(?:목차가|목차는|목차\\s*정보가)\\s*없습니다", t, perl = TRUE)) return(NULL)
  t
}

clean_publisher_review <- function(value) {
  t <- html_text_py(value)
  if (is.null(t)) return(NULL)
  t <- py_strip(sub("(*UCP)^출판사\\s*(?:리뷰|서평)\\s*", "", t, perl = TRUE))
  if (!nzchar(t) || grepl("(*UCP)(?i)^[■•·\\s]*(?:약식\\s*판권|판권\\s*[:：]|카피라이트\\s*표기|copyright\\b|[©ⓒ])", t, perl = TRUE))
    return(NULL)
  t
}

py_boolean <- function(value) {
  if (is.null(value) || is.list(value) || !length(value) || is.na(value[1])) return(NULL)
  v <- value[1]
  if (is.logical(v)) return(v)
  if (is.numeric(v)) return(if (v == 1) TRUE else if (v == 0) FALSE else NULL)
  if (v %in% c("1", "Y", "y", "true", "True")) return(TRUE)
  if (v %in% c("0", "N", "n", "false", "False")) return(FALSE)
  NULL
}

first_val <- function(...) {                                       # 파이썬 _first
  for (v in list(...)) if (!is.null(v) && !identical(v, "")) return(v)
  NULL
}

meta_val <- function(doc, key) {
  n <- xml2::xml_find_first(doc, sprintf(".//meta[@property='%s' or @name='%s']", key, key))
  if (inherits(n, "xml_missing")) NULL else text_value(xml2::xml_attr(n, "content"))
}

url_path <- function(u) sub("[?#].*$", "", sub("^[A-Za-z][A-Za-z0-9+.-]*://[^/?#]*", "", u %||% ""))
list_name_of <- function(u) sub("^/bestseller/", "", url_path(u))

# 확인된 data.bestSeller 구조를 읽고, 순위를 행 순서로 만들지 않음
parse_ranking_json <- function(payload, context = list()) {
  data  <- as_dict(dget(as_dict(payload), "data"))
  items <- as_arr(data[["bestSeller"]])
  flags <- c(md_choice = "mdChoice", only_kyobo = "onlyKyobo", limited_sale = "limitSale", gifts = "gifts",
             event = "event", special_order = "specialOrder", today_book = "todayBook")
  rows <- list()
  for (it in items) {
    if (!is_dict(it)) next
    info  <- as_dict(it[["productInfo"]])
    rank  <- exact_int(it[["prstRnkn"]]); prev <- exact_int(it[["frmrRnkn"]])
    count <- exact_int(it[["buyRevwNumc"]])
    pid   <- text_value(it[["saleCmdtid"]])
    r <- list(
      platform = "kyobo", country = "한국", code = "KR", currency = "KRW",
      list_name = list_name_of(context[["list_url"]] %||% ""),
      ranking_date = normalize_date(it[["ymw"]]) %||% normalize_date(context[["ranking_date"]]),
      rank = rank, rank_source = "api_prstRnkn",
      previous_rank = if (truthy(prev) && prev > 0) prev else NULL,
      previous_rank_raw = prev,
      is_new = if (!is.null(prev)) prev == 0 else NULL,
      rank_change = if (truthy(prev) && prev > 0 && truthy(rank) && rank > 0) prev - rank else NULL,
      product_id = pid, isbn13 = valid_isbn13(it[["cmdtCode"]]),
      isbn13_raw = text_value(it[["cmdtCode"]]), title = text_value(it[["cmdtName"]]),
      author = text_value(it[["chrcName"]]), publisher = text_value(it[["pbcmName"]]),
      release_date = normalize_date(it[["rlseDate"]]), list_price = number(it[["price"]]),
      sale_price = number(it[["sapr"]]), discount_rate = number(it[["dscnRate"]]),
      point_rate = number(it[["upntAcmlRate"]]), point_amount = number(it[["upntAcmlAmnt"]]),
      list_review_count_purchase = count, list_review_score_raw = it[["buyRevwRvgr"]],
      list_review_score = normalize_score(it[["buyRevwRvgr"]], count),
      list_review_count_source = "API.buyRevwNumc (구매 리뷰)",
      review_keyword = text_value(it[["revwEmtnKywrName"]]),
      subcategory_code = text_value(it[["saleCmdtClstCode"]]),
      age_limit = exact_int(it[["saleLmttAge"]]),
      sale_status_code = text_value(it[["saleCdtnCode"]]),
      shipping_text = html_text_py(info[["shippingText"]]))
    for (f in names(flags)) r <- set_field(r, f, py_boolean(info[[flags[[f]]]]))
    r <- c(r, list(
      intro_short = clean_description(it[["inbukCntt"]]), intro_short_source = "API.inbukCntt",
      list_page = context[["page_no"]], list_fetched_at = context[["fetched_at"]],
      list_url = context[["list_url"]], list_response_url = context[["response_url"]],
      product_url = if (truthy(pid)) sprintf(DETAIL_URL, pid) else NULL,
      ranking_item_json = json_text(it)))
    rows[[length(rows) + 1]] <- r
  }
  rows
}

# 목록 화면에서 읽은 실제 순위 배지만 쓰는 대체 경로 (위치로 순위를 추정하지 않음)
parse_ranking_dom <- function(snapshot, context = list()) {
  snapshot <- as_dict(snapshot)
  out <- list()
  for (x in as_arr(snapshot[["rows"]])) {
    if (!is_dict(x)) next
    rank  <- exact_int(x[["rank"]])
    score <- x[["rating_list"]]; count <- exact_int(x[["review_count_list"]])
    pid   <- text_value(x[["product_id"]])
    out[[length(out) + 1]] <- list(
      platform = "kyobo", country = "한국", code = "KR", currency = "KRW",
      list_name = list_name_of(context[["list_url"]] %||% ""),
      ranking_date = normalize_date(snapshot[["ranking_date"]]),
      rank = rank, rank_source = "dom_explicit_badge", product_id = pid,
      title = text_value(x[["title"]]), author = text_value(x[["author_list"]]),
      publisher = text_value(x[["publisher_list"]]), release_date = normalize_date(x[["publication_date_list"]]),
      list_price = number(x[["original_price_list"]]), sale_price = number(x[["sale_price_list"]]),
      discount_rate = number(x[["discount_percent_list"]]), point_amount = number(x[["points_list"]]),
      list_review_count_dom = count, list_review_score_dom_raw = score,
      list_review_score_dom = normalize_score(score, count),
      list_review_count_source = "DOM 목록 리뷰 표시 (API 구매리뷰와 별도)",
      review_keyword = text_value(x[["review_mood_list"]]), badges_list_raw = text_value(x[["badges"]]),
      rank_change_raw = text_value(x[["rank_change_raw"]]), rank_change_css = text_value(x[["rank_change_css"]]),
      shipping_text = text_value(x[["shipping_list"]]), cover_url_list = text_value(x[["cover_url_list"]]),
      adult_cover_placeholder = x[["adult_cover_placeholder"]], list_text_raw = x[["list_text_raw"]],
      intro_short = clean_description(x[["introduction_list"]]), intro_short_source = "DOM 목록 소개",
      product_url = if (truthy(x[["product_url"]])) x[["product_url"]] else if (truthy(pid)) sprintf(DETAIL_URL, pid) else NULL,
      list_page = context[["page_no"]], list_fetched_at = context[["fetched_at"]], list_url = context[["list_url"]])
  }
  out
}

# ---- Next.js 내장 자료(RSC) 읽기 ---------------------------------------------
make_ctx <- function(text) {
  b <- as.integer(charToRaw(enc2utf8(text)))
  list(bytes = b, special = which(b %in% c(34L, 92L, 91L, 93L, 123L, 125L)))
}
# 바이트 위치 pos에서 시작하는 JSON 값 하나를 읽음 (문자열 속 괄호·이스케이프 고려). list(value, end)
json_value_at <- function(ctx, pos) {
  b <- ctx$bytes; n <- length(b)
  while (pos <= n && b[pos] %in% c(32L, 9L, 10L, 13L)) pos <- pos + 1L
  if (pos > n) return(NULL)
  first <- b[pos]; end <- NA_integer_
  if (first == 123L || first == 91L || first == 34L) {
    sp <- ctx$special; k <- findInterval(pos - 1L, sp) + 1L
    depth <- 0L; in_str <- FALSE; skip <- -1L
    while (k <= length(sp)) {
      p <- sp[k]; c <- b[p]; k <- k + 1L
      if (p == skip) next
      if (in_str) {
        if (c == 92L) skip <- p + 1L
        else if (c == 34L) { in_str <- FALSE; if (depth == 0L) { end <- p; break } }
      } else if (c == 34L) {
        in_str <- TRUE
      } else if (c == 123L || c == 91L) {
        depth <- depth + 1L
      } else if (c == 125L || c == 93L) {
        depth <- depth - 1L
        if (depth == 0L) { end <- p; break }
      }
    }
  } else {
    stop_at <- which(b[pos:n] %in% c(44L, 125L, 93L, 32L, 9L, 10L, 13L))
    end <- if (length(stop_at)) pos + stop_at[1] - 2L else n
  }
  if (is.na(end) || end < pos) return(NULL)
  s <- rawToChar(as.raw(b[pos:end])); Encoding(s) <- "UTF-8"
  tryCatch(list(value = jsonlite::parse_json(s, simplifyVector = FALSE), end = end), error = function(e) NULL)
}

rsc_payload <- function(doc) {
  parts <- character()
  for (s in xml2::xml_text(xml2::xml_find_all(doc, ".//script"))) {
    if (!grepl("self.__next_f.push(", s, fixed = TRUE)) next
    s <- enc2utf8(s)
    m <- gregexpr("self.__next_f.push(", s, fixed = TRUE, useBytes = TRUE)[[1]]
    if (m[1] < 0) next
    ctx <- make_ctx(s); skip_until <- 0L
    for (st in m) {
      if (st < skip_until) next
      v <- json_value_at(ctx, st + 19L)
      if (is.null(v)) next
      skip_until <- v$end + 1L
      val <- v$value
      if (is.list(val) && is.null(names(val)) && length(val) > 1) {
        v1 <- val[[1]]
        if ((is.numeric(v1) || is.logical(v1)) && length(v1) == 1 && !is.na(v1) && v1 == 1 && is.character(val[[2]]))
          parts <- c(parts, val[[2]])
      }
    }
  }
  paste(parts, collapse = "")
}

# 줄 단위 JSON 레코드와 길이표시(T<16진수>,) 글자 레코드를 읽음. 길이는 UTF-8 바이트 기준
flight_records <- function(payload) {
  records <- list()
  if (!nzchar(payload)) return(records)
  raw <- charToRaw(enc2utf8(payload)); n <- length(raw); b <- as.integer(raw)
  nl <- which(b == 10L)
  next_nl <- function(from) { k <- findInterval(from - 1L, nl) + 1L; if (k <= length(nl)) nl[k] else n + 1L }
  is_hex <- function(x) (x >= 48L & x <= 57L) | (x >= 65L & x <= 70L) | (x >= 97L & x <= 102L)
  repl <- intToUtf8(0xFFFD)
  pos <- 1L
  while (pos <= n) {
    if (b[pos] == 10L || b[pos] == 13L) { pos <- pos + 1L; next }
    j <- pos
    while (j <= n && is_hex(b[j])) j <- j + 1L
    if (j == pos || j > n || b[j] != 58L) {                    # "키:" 모양이 아니면 다음 줄로
      nx <- next_nl(pos); if (nx > n) break
      pos <- nx + 1L; next
    }
    key <- tolower(rawToChar(raw[pos:(j - 1L)]))
    start <- j + 1L
    if (start <= n && b[start] == 84L) {                         # T<길이>,<글자>
      q <- start + 1L
      while (q <= n && is_hex(b[q])) q <- q + 1L
      if (q > start + 1L && q <= n && b[q] == 44L) {
        len <- strtoi(rawToChar(raw[(start + 1L):(q - 1L)]), 16L)
        s0 <- q + 1L; e0 <- s0 + len - 1L
        if (e0 > n) break
        txt <- if (len > 0) rawToChar(raw[s0:e0]) else ""
        Encoding(txt) <- "UTF-8"
        if (!validUTF8(txt)) txt <- iconv(txt, "UTF-8", "UTF-8", sub = repl)
        records[key] <- list(txt)
        pos <- e0 + 1L
        next
      }
    }
    end <- next_nl(start)
    if (end > start) {
      line <- rawToChar(raw[start:(end - 1L)]); Encoding(line) <- "UTF-8"
      v <- if (validUTF8(line)) tryCatch(list(value = jsonlite::parse_json(line, simplifyVector = FALSE)),
                                         error = function(e) NULL) else NULL
      if (!is.null(v)) records[key] <- list(v$value)              # 가져오기·힌트·오류 레코드는 자료가 아님
    }
    pos <- end + 1L
  }
  records
}

resolve_ref <- function(value, records, seen = character(), depth = 0) {
  if (depth > 35) return(NULL)
  if (is.character(value) && length(value) == 1 && !is.na(value)) {
    if (value == "$undefined") return(NULL)
    if (startsWith(value, "$$")) return(substring(value, 2))
    m <- rx1(value, "^\\$(?:L|@)?([0-9a-fA-F]+)\\z")
    if (!is.null(m)) {
      key <- tolower(m[2])
      if (key %in% names(records) && !(key %in% seen))
        return(resolve_ref(records[[key]], records, c(seen, key), depth + 1))
      return(NULL)
    }
    return(value)
  }
  if (is.list(value)) {
    out <- lapply(value, resolve_ref, records = records, seen = seen, depth = depth + 1)
    names(out) <- names(value)
    return(out)
  }
  value
}

objects_for_key <- function(text, key) {
  out <- list()
  if (!nzchar(text)) return(out)
  text <- enc2utf8(text)
  m <- gregexpr(paste0('"', key, '"\\s*:\\s*'), text, perl = TRUE, useBytes = TRUE)[[1]]
  if (m[1] < 0) return(out)
  ctx <- make_ctx(text)
  for (i in seq_along(m)) {
    v <- json_value_at(ctx, m[i] + attr(m, "match.length")[i])
    if (is.null(v)) next
    x <- v$value
    if (is_dict(x) || (is.character(x) && length(x) == 1 && startsWith(x, "$"))) out[[length(out) + 1]] <- x
  }
  out
}

walk_key <- function(value, key) {
  acc <- new.env(); acc$items <- list()
  rec <- function(v, depth) {
    if (depth > 25) return(invisible(NULL))
    if (is_dict(v)) {
      if (key %in% names(v)) {
        x <- v[[key]]
        if (is_dict(x) || (is.character(x) && length(x) == 1)) acc$items[[length(acc$items) + 1]] <- x
      }
      for (x in v) rec(x, depth + 1)
    } else if (is.list(v)) {
      for (x in v) rec(x, depth + 1)
    }
  }
  rec(value, 0)
  acc$items
}

# 주간순위는 항목 순서가 아니라 정확한 분야명으로 짝지음
parse_weekly_ranks <- function(weekly) {
  norm <- list()
  for (item in as_arr(weekly)) {
    if (!is_dict(item)) next
    label <- text_value(item[["label"]]); rank <- exact_int(item[["rank"]])
    if (truthy(label)) norm[[length(norm) + 1]] <- list(label = label, rank = if (truthy(rank) && rank > 0) rank else NULL)
  }
  one <- function(lbl) {
    r <- unique(unlist(lapply(norm, function(x)
      if (gsub("(*UCP)\\s+", "", x$label, perl = TRUE) == lbl && !is.null(x$rank)) x$rank)))
    if (length(r) == 1) r else NULL
  }
  list(weekly_best_domestic = one("국내도서"), weekly_best_manga = one("만화"),
       weekly_ranks_json = json_text(norm),
       weekly_best_text = if (length(norm)) paste(vapply(norm, function(x)
         paste0(x$label, " ", if (is.null(x$rank)) "None" else py_str(x$rank), "위"), ""), collapse = "; ") else NULL)
}

section_text <- function(doc, xpath) {
  n <- xml2::xml_find_first(doc, xpath)
  if (inherits(n, "xml_missing")) NULL else node_text_py(n)
}
sec_id <- function(id) sprintf(".//*[@id='%s']", id)

dom_basic_info <- function(doc) {
  keys <- character(); vals <- list()
  for (row in xml2::xml_find_all(doc, ".//*[@id='bookBasicInfo']//table//tr | .//table[@aria-label='상품정보']//tr")) {
    ths <- xml2::xml_find_all(row, ".//th"); tds <- xml2::xml_find_all(row, ".//td")
    if (length(ths) && length(tds)) {
      k <- py_strip(paste(xml2::xml_text(xml2::xml_find_all(ths[[1]], ".//text()")), collapse = " "))
      v <- node_text_py(tds[[1]])
      i <- match(k, keys)
      if (is.na(i)) { keys <- c(keys, k); vals[length(vals) + 1] <- list(v) } else vals[i] <- list(v)
    }
  }
  if (!length(keys)) return(EMPTY_DICT)
  names(vals) <- keys
  vals
}

# 요청한 상품만 읽고, 내장 자료와 화면 구역을 합침
parse_detail <- function(html, product_id) {
  src <- if (is.null(html) || !length(html) || is.na(html[1]) || !nzchar(py_strip(html))) "<html></html>" else html
  doc <- tryCatch(xml2::read_html(src, options = HTML_OPTS),
                  error = function(e) xml2::read_html("<html></html>", options = HTML_OPTS))
  payload <- rsc_payload(doc)
  records <- flight_records(payload)
  warnings <- character()
  next_data <- EMPTY_DICT
  nd <- xml2::xml_find_first(doc, ".//script[@id='__NEXT_DATA__']")
  if (!inherits(nd, "xml_missing")) {
    next_data <- tryCatch(jsonlite::parse_json(xml2::xml_text(nd), simplifyVector = FALSE),
                          error = function(e) { warnings <<- c(warnings, "invalid_next_data"); EMPTY_DICT })
  }
  candidates <- c(objects_for_key(payload, "top"), walk_key(next_data, "top"))
  for (v in records) candidates <- c(candidates, walk_key(v, "top"))
  candidates <- lapply(candidates, function(x) as_dict(resolve_ref(x, records)))
  pid <- py_str(product_id)
  top <- Find(function(x) !is.null(x[["saleCmdtId"]]) && py_str(x[["saleCmdtId"]]) == pid, candidates) %||% EMPTY_DICT
  has_wrong <- length(candidates) > 0 && !length(top) &&
    any(vapply(candidates, function(x) truthy(x[["saleCmdtId"]]), logical(1)))
  canonical <- meta_val(doc, "og:url")
  if (truthy(canonical) && !is.null(cm <- rx1(canonical, "/detail/(S\\d+)"))) has_wrong <- has_wrong || cm[2] != pid
  if (has_wrong)
    return(list(product_id = product_id, detail_url = sprintf(DETAIL_URL, product_id),
                detail_status = "no_data", parser_warnings_json = json_text(list("product_identity_mismatch"))))

  summaries <- c(objects_for_key(payload, "summary"), walk_key(next_data, "summary"))
  summaries <- lapply(summaries, function(x) as_dict(resolve_ref(x, records)))
  summaries <- Filter(function(x) is_dict(x[["basicInfo"]]), summaries)
  expected <- valid_isbn13(top[["cmdtCode"]])
  sum_isbn <- function(x) valid_isbn13(dget(as_dict(x[["basicInfo"]]), "isbn"))
  matching <- Filter(function(x) truthy(expected) && identical(sum_isbn(x), expected), summaries)
  compatible <- Filter(function(x) !truthy(expected) || !truthy(sum_isbn(x)) || identical(sum_isbn(x), expected), summaries)
  summary <- if (length(matching)) matching[[1]] else if (length(compatible) == 1) compatible[[1]] else EMPTY_DICT
  if (length(compatible) < length(summaries)) warnings <- c(warnings, "summary_isbn_mismatch_not_used")
  if (!length(summary) && length(summaries)) warnings <- c(warnings, "ambiguous_summary_not_used")
  basic <- as_dict(summary[["basicInfo"]]); intro <- as_dict(summary[["intro"]])
  dom_basic <- dom_basic_info(doc)
  section_ids <- c("bookDescription", "bookIntro", "bookCategory", "contentTable", "bookInside",
                   "detailInfo", "productComposition", "authorWord", "publisherReview")
  sections <- setNames(lapply(section_ids, function(k) section_text(doc, sec_id(k))), section_ids)

  roles <- character(); translators <- character(); author_list <- list()
  for (a in as_arr(top[["authors"]])) {
    a <- as_dict(a)
    role <- text_value(dget(as_dict(a[["role"]]), "roleCodeName"))
    nms <- unlist(lapply(as_arr(a[["info"]]), function(x) if (is_dict(x) && truthy(x[["chrcName"]])) py_str(x[["chrcName"]])))
    if (length(nms)) {
      roles <- c(roles, if (truthy(role)) paste0(role, ": ", paste(nms, collapse = ", ")) else paste(nms, collapse = ", "))
      for (nm in nms) author_list[[length(author_list) + 1]] <- list(name = nm, role = role)
      if (truthy(role) && (grepl("번역", role, fixed = TRUE) || grepl("옮김", role, fixed = TRUE))) translators <- c(translators, nms)
    }
  }
  if (!length(roles)) { dr <- section_text(doc, sec_id("author-info")); if (truthy(dr)) roles <- c(roles, dr) }
  publisher <- as_dict(top[["publisher"]]); series <- as_dict(top[["authorSectionTitle"]])
  cats <- as_arr(top[["category"]])
  if (!length(cats)) {
    for (cat in as_arr(intro[["categoriList"]])) { cats <- as_arr(dget(as_dict(cat), "bookCategory")); if (length(cats)) break }
  }
  cat_labels <- unlist(lapply(cats, function(c) if (is_dict(c) && truthy(c[["label"]])) py_str(c[["label"]])))
  if (!length(cat_labels)) {
    labs <- vapply(xml2::xml_find_all(doc, ".//*[@id='bookCategory']//a"), function(a)
      py_strip(paste(xml2::xml_text(xml2::xml_find_all(a, ".//text()")), collapse = " ")), "")
    cat_labels <- unique(labs[nzchar(labs)])
  }
  review <- as_dict(top[["reviewScore"]])
  review_raw_dom <- section_text(doc, sec_id("klover-review-info"))
  rcm <- rx1(review_raw_dom %||% "", "(*UCP)리뷰\\s*\\(?\\s*([\\d,]+)")
  rev_count_dom <- if (!is.null(rcm)) number(rcm[2], integer = TRUE) else NULL
  score_dom <- number(before_first(review_raw_dom %||% "", "리뷰"))
  review_count <- exact_int(review[["count"]])
  isbn_raw <- first_val(basic[["isbn"]], top[["cmdtCode"]], dom_basic[["ISBN"]])
  isbn <- valid_isbn13(isbn_raw)
  if (truthy(isbn_raw) && !truthy(isbn)) warnings <- c(warnings, "invalid_isbn13")
  size <- if (truthy(dom_basic[["쪽수/크기"]])) dom_basic[["쪽수/크기"]] else ""
  pm <- rx1(size, "(*UCP)([\\d,]+)\\s*쪽")
  dm <- rx1(size, "(*UCP)(\\d+(?:\\.\\d+)?)\\s*[*×x]\\s*(\\d+(?:\\.\\d+)?)(?:\\s*[*×x]\\s*(\\d+(?:\\.\\d+)?))?\\s*mm")
  wm <- rx1(size, "(*UCP)([\\d,]+)\\s*g\\b")
  original <- if (truthy(dom_basic[["원서명/저자명"]])) dom_basic[["원서명/저자명"]] else dom_basic[["원서(번역서)명/저자명"]]
  original_parts <- if (truthy(original) && grepl("/", original, fixed = TRUE)) {
    k <- max(gregexpr("/", original, fixed = TRUE)[[1]]); list(substr(original, 1, k - 1), substring(original, k + 1))
  } else list(original, NULL)
  explanation <- character()
  for (e in as_arr(intro[["explanation"]])) { cl <- clean_description(dget(as_dict(e), "content")); if (truthy(cl)) explanation <- c(explanation, cl) }
  og_desc <- meta_val(doc, "og:description")
  desc_candidates <- list(
    dom_bookDescription = clean_description(sections[["bookDescription"]]),
    embedded_summary_intro = if (length(explanation)) paste(unique(explanation), collapse = "\n\n") else NULL,
    dom_bookIntro = clean_description(sections[["bookIntro"]]),
    meta_og_description = clean_description(og_desc))
  hit <- Find(function(k) truthy(desc_candidates[[k]]), names(desc_candidates))
  desc_source <- hit; description <- if (!is.null(hit)) desc_candidates[[hit]] else NULL
  if (!truthy(description) && truthy(og_desc)) warnings <- c(warnings, "description_missing_or_template")
  toc_raw <- sections[["contentTable"]]; publisher_review_raw <- sections[["publisherReview"]]
  toc <- clean_toc(toc_raw); pub_review <- clean_publisher_review(publisher_review_raw)
  if (truthy(toc_raw) && !truthy(toc)) warnings <- c(warnings, "toc_absent_notice")
  if (truthy(publisher_review_raw) && !truthy(pub_review)) warnings <- c(warnings, "publisher_review_copyright_or_empty")
  award_rows <- character()
  for (a in as_arr(intro[["awardList"]])) {
    a <- as_dict(a)
    nm <- paste(unlist(lapply(c("dsplMenuName1", "dsplMenuName2", "dsplMenuName3"), function(k) if (truthy(a[[k]])) py_str(a[[k]]))), collapse = " > ")
    when <- paste(unlist(lapply(c("year", "month", "week"), function(k) if (truthy(a[[k]])) py_str(a[[k]]))), collapse = " ")
    if (nzchar(nm)) award_rows <- c(award_rows, paste0(nm, if (nzchar(when)) paste0(" (", when, ")") else ""))
  }
  ebook <- unlist(lapply(as_arr(top[["relatedList"]]), function(x)
    if (is_dict(x) && tolower(py_str(x[["name"]] %||% "")) == "ebook") number(x[["price"]])))
  thumb <- NULL
  for (x in as_arr(top[["thumbnails"]])) if (is_dict(x) && truthy(x[["imgUrladrs"]])) { thumb <- x[["imgUrladrs"]]; break }
  title <- first_val(top[["title"]], section_text(doc, ".//h1"), meta_val(doc, "og:title"))
  if (truthy(title)) title <- sub("(*UCP)\\s*[-|]\\s*교보문고\\s*$", "", if (is.list(title)) json_text(title) else py_str(title), perl = TRUE)
  dom_publisher <- section_text(doc, ".//*[@id='publisher-info']//a")
  imgs <- xml2::xml_find_all(doc, ".//*[@id='bookIntro']//img | .//*[@id='detailInfo']//img | .//*[@id='bookInside']//img")
  srcs <- vapply(imgs, function(e) {
    s <- xml2::xml_attr(e, "src"); if (is.na(s) || !nzchar(s)) s <- xml2::xml_attr(e, "data-src")
    if (is.na(s)) "" else s }, "")
  content_images <- unique(srcs[nzchar(srcs)])
  join_or_null <- function(x, sep) if (length(x)) paste(x, collapse = sep) else NULL
  sub_texts <- unlist(lapply(as_arr(top[["subtitle"]]), function(x) if (is_dict(x) && truthy(x[["text"]])) py_str(x[["text"]])))
  coll <- unlist(lapply(c("srsName1", "srsName2"), function(k) if (truthy(series[[k]])) py_str(series[[k]])))
  badges <- unlist(lapply(as_arr(top[["badgeList"]]), function(x) if (is_dict(x) && truthy(x[["label"]])) py_str(x[["label"]])))
  cat_code <- NULL
  for (x in rev(cats)) if (is_dict(x) && truthy(x[["code"]])) { cat_code <- x[["code"]]; break }

  out <- list(
    product_id = product_id, detail_url = sprintf(DETAIL_URL, product_id), detail_title = title,
    subtitle = join_or_null(sub_texts, "; "),
    authors = join_or_null(roles, "; "), translator = join_or_null(unique(translators), "; "),
    publisher_collection = first_val(join_or_null(coll, " / "),
                                     if (truthy(dom_basic[["시리즈"]])) dom_basic[["시리즈"]] else dom_basic[["시리즈명"]]),
    publisher_collection_volume_raw = series[["srsVlmNumb"]],
    detail_publisher = first_val(dget(as_dict(publisher[["label"]]), "text"), dom_publisher),
    pub_date = normalize_date(publisher[["pubDate"]]) %||% normalize_date(dom_basic[["발행(출시)일자"]]),
    first_print_date = normalize_date(publisher[["fstDate"]]),
    detail_isbn13 = isbn, detail_isbn13_raw = text_value(isbn_raw),
    pages = first_val(number(basic[["page"]], integer = TRUE, positive = TRUE),
                      if (!is.null(pm)) number(pm[2], integer = TRUE, positive = TRUE)),
    width_mm = first_val(number(basic[["width"]], positive = TRUE), if (!is.null(dm)) number(dm[2], positive = TRUE)),
    length_mm = first_val(number(basic[["vertical"]], positive = TRUE), if (!is.null(dm)) number(dm[3], positive = TRUE)),
    thickness_mm = first_val(number(basic[["height"]], positive = TRUE),
                             if (!is.null(dm) && nzchar(dm[4])) number(dm[4], positive = TRUE)),
    weight_g = first_val(number(basic[["weight"]], positive = TRUE), if (!is.null(wm)) number(wm[2], positive = TRUE)),
    size_weight_raw = if (nzchar(size)) size else NULL, total_volumes_raw = dom_basic[["총권수"]],
    original_title = first_val(text_value(basic[["signature"]]), text_value(original_parts[[1]])),
    original_author = first_val(text_value(basic[["author"]]), text_value(original_parts[[2]])),
    original_title_author_raw = original,
    language = first_val(text_value(basic[["language"]]), dom_basic[["언어"]]),
    category_path = join_or_null(cat_labels, " > "),
    category_code = cat_code)
  out <- c(out, parse_weekly_ranks(top[["weeklyBest"]]))
  out <- c(out, list(
    detail_review_score_raw = review[["score"]], detail_review_score = normalize_score(review[["score"]], review_count),
    detail_review_count_api = review_count, detail_review_count_api_source = "embedded top.reviewScore.count (집계 정의 확인 필요)",
    detail_review_score_dom_raw = score_dom, detail_review_score_dom = normalize_score(score_dom, rev_count_dom),
    detail_review_count_dom = rev_count_dom, detail_review_count_dom_source = "DOM #klover-review-info (API와 별도)",
    review_detail_dom_raw = review_raw_dom, review_top_emotion = text_value(review[["text"]]),
    detail_list_price = first_val(number(top[["originalPrice"]]), number(section_text(doc, ".//*[@data-ga4-role='price-original']"))),
    detail_sale_price = first_val(number(top[["salePrice"]]), number(section_text(doc, ".//*[@data-ga4-role='price-sale']"))),
    detail_discount_rate = number(top[["discountRate"]]), reward_amount = number(top[["rewardAmount"]]),
    stock_qty = number(top[["realInvnQntt"]], integer = TRUE),
    like_count = number(dget(as_dict(top[["policy"]]), "likeCount"), integer = TRUE),
    badges_detail_raw = join_or_null(badges, "; "),
    md_memo = html_text_py(top[["mdMemo"]]), recommendations_awards_raw = join_or_null(award_rows, "; "),
    ebook_price = if (length(ebook)) ebook[1] else NULL,
    description_detail = description, description_detail_source = desc_source,
    description_meta_raw = og_desc, table_of_contents = toc, table_of_contents_raw = toc_raw,
    publisher_review = pub_review, publisher_review_raw = publisher_review_raw,
    book_inside = sections[["bookInside"]], composition_detail = sections[["productComposition"]],
    author_word = sections[["authorWord"]], content_image_urls_json = json_text(as.list(content_images)),
    image_url = first_val(thumb, meta_val(doc, "og:image")),
    basic_info_json = json_text(basic), basic_info_dom_json = json_text(dom_basic),
    author_roles_json = json_text(author_list), category_json = json_text(cats),
    content_sections_json = json_text(sections), top_json = json_text(top), summary_json = json_text(summary),
    detail_status = if (length(top) && truthy(title) && truthy(isbn)) "ok" else
      if (truthy(title) && (length(top) || length(dom_basic))) "partial" else "no_data",
    detail_source = if (length(top) && length(dom_basic)) "embedded_and_dom" else if (length(top)) "embedded" else "dom",
    parser_warnings_json = json_text(as.list(warnings))))
  out
}


# 4. 검증 · 합치기 · 저장 -----------------------------------------------------
py_list <- function(x) paste0("[", paste(vapply(x, function(v) if (is.null(v)) "None" else py_str(v), ""), collapse = ", "), "]")
is_int_rank <- function(n) is.numeric(n) && length(n) == 1 && !is.na(n) && n == floor(n)
dup_values <- function(vals) {                       # 두 번 이상 나온 값 (처음 나온 순서)
  keys <- vapply(vals, function(v) if (is.null(v)) "\001None" else py_str(v), "")
  d <- unique(keys[duplicated(keys)])
  lapply(d, function(k) vals[[match(k, keys)]])
}

validate_ranking_page <- function(rows, page_no, per_page = 20) {
  ranks <- lapply(rows, function(r) r[["rank"]])
  if (!all(vapply(ranks, is_int_rank, logical(1))))
    stop(py_error("ValueError", "실제 순위를 정수로 확인할 수 없습니다. 상품 순서로 보완하지 않습니다."))
  rk <- as.numeric(unlist(ranks))
  expected <- as.numeric(seq((page_no - 1) * per_page + 1, page_no * per_page))
  if (!identical(sort(rk), expected))
    stop(py_error("ValueError", sprintf("%d페이지 순위 누락/반복: %s; 기대값 %s", page_no, py_list(rk), py_list(expected))))
  ids <- vapply(rows, function(r) { p <- r[["product_id"]]; if (truthy(p)) py_str(p) else "" }, "")
  if (any(!grepl("^S\\d+\\z", ids, perl = TRUE)) || anyDuplicated(ids))
    stop(py_error("ValueError", sprintf("%d페이지 상품 ID 누락/중복", page_no)))
  dates <- unique(vapply(rows, function(r) { d <- r[["ranking_date"]]; if (is.null(d)) NA_character_ else py_str(d) }, ""))
  if (length(dates) != 1 || is.na(dates) || !nzchar(dates))
    stop(py_error("ValueError", "랭킹 기준일 누락/혼합. 수집일로 대체하지 않습니다."))
  if (!grepl("^\\d{4}-\\d{1,2}-\\d{1,2}\\z", dates, perl = TRUE) || is.na(as.Date(dates, "%Y-%m-%d")))
    stop(py_error("ValueError", sprintf("time data '%s' does not match format '%%Y-%%m-%%d'", dates)))
  TRUE
}

validate_snapshot <- function(rows, top_n) {
  ranks <- lapply(rows, function(r) r[["rank"]])
  ids   <- lapply(rows, function(r) r[["product_id"]])
  dates <- unique(lapply(rows, function(r) r[["ranking_date"]]))
  int_ok <- vapply(ranks, is_int_rank, logical(1))
  rk <- vapply(ranks, function(n) if (is.numeric(n) && length(n) == 1) as.numeric(n) else NA_real_, 0)
  missing <- setdiff(seq_len(top_n), rk[!is.na(rk)])
  bad <- !int_ok
  bad[!bad] <- rk[!bad] < 1 | rk[!bad] > top_n
  extra <- ranks[bad]
  date_txt <- vapply(dates, function(d) if (is.null(d)) "None" else py_str(d), "")
  id_ok <- vapply(ids, function(p) grepl("^S\\d+\\z", if (truthy(p)) py_str(p) else "", perl = TRUE), logical(1))
  dup_r <- dup_values(ranks); dup_i <- dup_values(ids)
  complete <- length(rows) == top_n && !length(missing) && !length(dup_r) && !length(dup_i) && !length(extra) &&
    length(dates) == 1 && !is.null(dates[[1]]) && !identical(dates[[1]], "") && all(id_ok)
  list(complete = complete, count = length(rows), missing_ranks = as.list(sort(missing)),
       duplicate_ranks = dup_r, duplicate_ids = dup_i, extra_ranks = extra,
       ranking_dates = as.list(sort(date_txt)))
}

first_present <- function(...) {
  for (v in list(...)) if (!is.null(v) && nzchar(py_strip(if (is.list(v)) json_text(v) else py_str(v)))) return(v)
  NULL
}

merge_records <- function(ranking, detail_map) {
  records <- lapply(ranking, function(r) {
    pid <- r[["product_id"]]
    d <- if (!is.null(pid) && pid %in% names(detail_map)) detail_map[[pid]] else EMPTY_DICT
    if (length(d) && !identical(d[["product_id"]], pid)) stop(py_error("ValueError", "상세정보 상품 ID 불일치"))
    x <- r
    for (k in names(d)) x[k] <- list(d[[k]])
    # 플랫폼·시장·통화는 연구 설계 상수. 원작 국가/원작 언어를 뜻하지 않습니다.
    x[c("platform", "country", "code", "currency")] <- list("kyobo", "대한민국", "KR", "KRW")
    x <- set_field(x, "title_final", first_present(r[["title"]], d[["detail_title"]]))
    x <- set_field(x, "isbn13_final", first_present(r[["isbn13"]], d[["detail_isbn13"]]))
    x <- set_field(x, "publisher_final", first_present(d[["detail_publisher"]], r[["publisher"]]))
    x <- set_field(x, "publication_date", first_present(d[["pub_date"]], r[["release_date"]]))
    x <- set_field(x, "contributors", first_present(d[["authors"]], r[["author"]]))
    x <- set_field(x, "price_value", first_present(r[["sale_price"]], d[["detail_sale_price"]]))
    x <- set_field(x, "price_source", if (!is.null(r[["sale_price"]])) "list_api_or_dom" else
      if (!is.null(d[["detail_sale_price"]])) "detail" else NULL)
    description <- clean_description(d[["description_detail"]])
    short <- clean_description(r[["intro_short"]])
    x <- set_field(x, "description", if (truthy(description)) description else short)
    x <- set_field(x, "description_source", if (truthy(description)) d[["description_detail_source"]] else
      if (truthy(short)) "ranking_intro_short" else NULL)
    x <- set_field(x, "description_available", truthy(x[["description"]]))
    # 의미가 다른 리뷰 수는 통합하지 않습니다. 목록 구매평점을 기본 비교값으로 사용합니다.
    rating <- if ("list_review_score" %in% names(r)) r[["list_review_score"]] else r[["list_review_score_dom"]]
    x <- set_field(x, "rating_10", rating)
    x <- set_field(x, "rating_5_rescaled", if (!is.null(rating)) rating / 2 else NULL)
    x <- set_field(x, "rating_source", if (!is.null(rating)) r[["rank_source"]] else NULL)
    x <- set_field(x, "rating_scale_original", 10)
    x <- set_field(x, "product_url", if (truthy(d[["detail_url"]])) d[["detail_url"]] else sprintf(DETAIL_URL, pid))
    x <- set_field(x, "detail_status", if ("detail_status" %in% names(d)) d[["detail_status"]] else "pending")
    # 작품 시리즈/권차는 출판 라벨이나 제목 숫자에서 단정하지 않음. 연구자가 확인 후 코딩.
    x <- set_field(x, "work_series", NULL)
    x <- set_field(x, "work_volume", NULL)
    x <- set_field(x, "original_country", NULL)
    x <- set_field(x, "work_coding_status", "not_coded")
    x
  })
  if (!length(records)) return(records)
  records[order(vapply(records, function(x) as.numeric(x[["rank"]] %||% NA), 0))]
}

# 기록 목록 → 표 (열 순서 = 처음 나온 순서, 목록·사전 값은 JSON 글자로)
column_vector <- function(vals) {
  empty <- vapply(vals, function(v) is.null(v) || (is.atomic(v) && length(v) == 1 && is.na(v)), logical(1))
  keep <- vals[!empty]
  if (!length(keep)) return(rep(NA, length(vals)))
  scalar <- all(vapply(keep, function(v) is.atomic(v) && length(v) == 1, logical(1)))
  if (scalar && all(vapply(keep, is.logical, logical(1)))) { out <- rep(NA, length(vals)); out[!empty] <- unlist(keep); return(out) }
  if (scalar && all(vapply(keep, is.numeric, logical(1)))) { out <- rep(NA_real_, length(vals)); out[!empty] <- as.numeric(unlist(keep)); return(out) }
  out <- rep(NA_character_, length(vals))
  out[!empty] <- vapply(keep, function(v) if (is.atomic(v) && length(v) == 1) py_str(v) else json_text(v), "")
  out
}
records_to_df <- function(records, columns = NULL) {
  cols <- columns %||% unique(unlist(lapply(records, names)))
  if (is.null(cols)) cols <- character()
  out <- lapply(cols, function(k) column_vector(lapply(records, function(r) r[[k]])))
  structure(setNames(out, cols), row.names = .set_row_names(length(records)), class = "data.frame")
}
excel_text <- function(v) {
  v <- gsub("[\\x01-\\x08\\x0b\\x0c\\x0e-\\x1f]", "", v, perl = TRUE)
  long <- !is.na(v) & nchar(v) > 32000
  v[long] <- paste0(substr(v[long], 1, 31920), "\n[긴 원문: kyobo_rds 의 RDS 및 raw 폴더 참조]")
  v
}
excelize <- function(df) { for (k in names(df)) if (is.character(df[[k]])) df[[k]] <- excel_text(df[[k]]); df }
# 덮어쓰기 (엑셀·백신 등이 잠깐 잡고 있으면 조금 기다렸다 다시)
safe_replace <- function(tmp, dest, tries = 3) {
  if (dir.exists(dest)) return(FALSE)
  for (k in seq_len(tries)) {
    if (isTRUE(suppressWarnings(file.rename(tmp, dest)))) return(TRUE)
    if (isTRUE(suppressWarnings(file.copy(tmp, dest, overwrite = TRUE)))) { unlink(tmp); return(TRUE) }
    if (k < tries) Sys.sleep(1)
  }
  FALSE
}
dump_json <- function(path, value) {
  dir.create(dirname(path), recursive = TRUE, showWarnings = FALSE)
  tmp <- paste0(path, ".tmp")
  txt <- jsonlite::toJSON(value, auto_unbox = TRUE, null = "null", na = "null", digits = NA, pretty = TRUE, force = TRUE)
  writeBin(charToRaw(enc2utf8(as.character(txt))), tmp)
  if (!safe_replace(tmp, path)) { unlink(tmp); warning("저장하지 못한 파일: ", path, call. = FALSE) }
  invisible(path)
}
write_gz <- function(path, text) {
  con <- gzfile(path, "wb"); on.exit(close(con))
  writeBin(charToRaw(enc2utf8(text)), con)
}

# 검증 결과를 manifest에 기록하고, xlsx 경로를 주면 엑셀(data 시트 하나)도 저장
#  (중간 상태는 RDS에만 저장하고, 엑셀은 그 주 수집을 다 마쳤을 때만 만듭니다)
export_results <- function(ranking, details, manifest, errors, config, xlsx = NULL) {
  records <- merge_records(ranking, details)
  validation <- validate_snapshot(ranking, config$top_n)
  state <- manifest[["ranking_recheck"]] %||% "NOT_DONE"
  status <- if (isTRUE(validation$complete) && identical(state, "PASS")) "COMPLETE" else
    if (identical(state, "UNCONFIRMED") && ranking_ready(ranking, manifest, config)) "UNCONFIRMED" else "PARTIAL"
  ok_count <- sum(vapply(details, function(d) identical(d[["detail_status"]], "ok"), logical(1)))
  st <- vapply(records, function(r) if (is.null(r[["detail_status"]])) "None" else py_str(r[["detail_status"]]), "")
  counts <- if (length(st)) { u <- unique(st); setNames(lapply(u, function(s) sum(st == s)), u) } else EMPTY_DICT
  manifest <- set_field(manifest, "last_saved_at", now_kst())
  manifest <- set_field(manifest, "validation", validation)
  manifest <- set_field(manifest, "ranking_status", status)
  manifest <- set_field(manifest, "details_ok", ok_count)
  manifest <- set_field(manifest, "details_target", length(ranking))
  manifest <- set_field(manifest, "detail_status_counts", counts)
  df <- records_to_df(records)
  df$ranking_recheck <- rep(state, nrow(df))
  df$ranking_unconfirmed_pages <- rep(unconfirmed_pages(manifest), nrow(df))
  leading <- c("platform", "country", "code", "currency", "ranking_date", "rank", "product_id", "isbn13_final",
               "title_final", "contributors", "publisher_final", "publication_date", "price_value",
               "rating_10", "rating_5_rescaled", "list_review_count_purchase", "category_path", "description")
  cols <- c(intersect(leading, names(df)), setdiff(names(df), leading))
  df <- df[, cols, drop = FALSE]
  if (is.null(xlsx)) return(list(data = df, xlsx = NULL, manifest = manifest))
  dir.create(dirname(xlsx), recursive = TRUE, showWarnings = FALSE)
  tmp <- sub("\\.xlsx$", ".writing.xlsx", xlsx)
  writexl::write_xlsx(list(data = excelize(df)), tmp, format_headers = TRUE)
  if (!safe_replace(tmp, xlsx)) { unlink(tmp); stop("엑셀 파일을 쓰지 못했습니다 (열려 있으면 닫고 다시 실행하세요): ", xlsx) }
  list(data = df, xlsx = xlsx, manifest = manifest)
}

# 5. 브라우저 (chromote: 크롬을 화면 없이 띄워 교보 페이지를 그대로 엶) ----------------
#  목록: 페이지가 스스로 부르는 목록 API 응답을 가로채 그대로 저장 (파이썬판의 response 감시와 같은 역할)
#  상세: 페이지를 연 뒤 '도서정보 탭'을 누르고 각 구역까지 내려가 늦게 뜨는 소개·목차까지 받은 HTML을 해석

ACCEPT_LANG <- "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7"

# 새 문서마다 페이지 스크립트보다 먼저 실행: fetch/XHR 중 목록 API(best-seller/online) 응답을 window.__kyCap 에 보관
CAPTURE_JS <- r"---((() => {
  if (window.__kyCapInstalled) return;
  window.__kyCapInstalled = true;
  window.__kyCap = [];
  const match = (u) => {
    try {
      const x = new URL(String(u), location.href);
      return (x.hostname.endsWith('.kyobobook.co.kr') && x.pathname.includes('best-seller/online')) ? x : null;
    } catch (e) { return null; }
  };
  const push = (x, status, body) => {
    try { window.__kyCap.push({url: x.href, page: x.searchParams.get('page'), status: status, body: body}); } catch (e) {}
  };
  const origFetch = window.fetch;
  if (origFetch) {
    window.fetch = function(...args) {
      const p = origFetch.apply(this, args);
      try {
        const req = args[0];
        const reqUrl = (req && typeof req === 'object' && 'url' in req) ? req.url : req;
        p.then(r => {
          const x = match(r.url || reqUrl);
          if (!x) return;
          const s = r.status;
          r.clone().text().then(t => push(x, s, t), () => push(x, s, null));
        }, () => {});
      } catch (e) {}
      return p;
    };
  }
  const XO = XMLHttpRequest.prototype.open, XS = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function(method, url, ...rest) {
    try { this.__kyUrl = url; } catch (e) {}
    return XO.call(this, method, url, ...rest);
  };
  XMLHttpRequest.prototype.send = function(...args) {
    try {
      this.addEventListener('loadend', () => {
        const x = match(this.responseURL || this.__kyUrl);
        if (!x) return;
        let body = null;
        try {
          if (this.responseType === '' || this.responseType === 'text') body = this.responseText;
          else if (this.responseType === 'json') body = JSON.stringify(this.response);
        } catch (e) {}
        push(x, this.status, body);
      });
    } catch (e) {}
    return XS.apply(this, args);
  };
})();)---"

LIST_JS <- r"---(() => {
  const clean = s => (s || '').replace(/\s+/g, ' ').trim();
  const text = e => clean(e?.textContent);
  const num = s => { const m = clean(s).replace(/,/g,'').match(/\d+(?:\.\d+)?/); return m ? Number(m[0]) : null; };
  const rows = [];
  const seen = new Set();
  for (const a of document.querySelectorAll('a.prod_link.line-clamp-2')) {
    const card = a.closest('li');
    const id = a.href.match(/\/detail\/(S\d+)/)?.[1];
    if (!card || !id || seen.has(id)) continue;
    const rankBox = card.querySelector('div.block[class*="min-w-"]');
    const rankSpan = rankBox?.querySelector(':scope > span');
    const desc = rankBox?.querySelector('svg desc');
    let rank = null;
    if (/^\d+$/.test(text(rankSpan))) rank = Number(text(rankSpan));
    else if (/교보문고\s*Best\s*1$/i.test(text(desc))) rank = 1;
    if (rank === null) continue;  // 추천 도서 등 비순위 카드는 제외
    const cover = [...card.querySelectorAll('a.prod_link img')].find(e=>e.alt && e.alt!=='check');
    const title = clean([...a.childNodes].filter(n=>n.nodeType===3).map(n=>n.textContent).join(' ')) || cover?.alt || text(a);
    const info = a.parentElement;
    const date = card.querySelector('span.date');
    const byline = text(date?.parentElement);
    const parts = byline.split('·').map(clean);
    const priceS = info.querySelector('s');
    const priceBox = priceS?.parentElement?.parentElement || [...info.children].find(e=>e.classList.contains('mt-3'))?.firstElementChild;
    const priceText = text(priceBox);
    const prices = [...priceText.matchAll(/([\d,]+)\s*원/g)].map(m=>num(m[1]));
    const discount = priceText.match(/(\d+(?:\.\d+)?)\s*%/);
    const points = priceText.match(/([\d,]+)\s*p\b/i);
    const reviewText = text(info);
    const review = reviewText.match(/(\d+(?:\.\d+)?)\s*\(\s*([\d,]+)\s*개의 리뷰\s*\)/);
    const rankRow = rankBox?.parentElement?.parentElement;
    const change = rankRow ? [...rankRow.children].find(e=>!e.contains(rankBox)) : null;
    const badges = [...info.querySelectorAll('span.font-text-m')].map(text).filter(Boolean);
    const intro = info.querySelector('p.line-clamp-2, p.line-clamp-3, .prod_introduction, div.line-clamp-2.mt-3');
    const shipping = [...card.querySelectorAll('ul')].map(e=>clean(e.innerText)).filter(Boolean).join(' | ');
    const mood = review ? reviewText.slice(review.index+review[0].length).match(/^(?:\s*)(최고예요|재밌어요|힐링돼요|고마워요|도움돼요|쉬웠어요)/)?.[1] : null;
    seen.add(id);
    rows.push({rank, product_id:id, title, title_display:text(a), product_url:a.href,
      author_list:parts.length>=3 ? parts.slice(0,-2).join(' · ') : null,
      publisher_list:parts.length>=3 ? parts[parts.length-2] : null,
      publication_date_list:text(date), byline_raw:byline,
      sale_price_list:prices[0]??null, original_price_list:num(text(priceS)),
      discount_percent_list:discount?Number(discount[1]):null, points_list:points?num(points[1]):null,
      rating_list:review?Number(review[1]):null, review_count_list:review?num(review[2]):null,
      review_mood_list:mood||null, badges:badges.join(' | '),
      rank_change_raw:text(change), rank_change_css:change?.className||null,
      shipping_list:shipping, cover_url_list:cover?.currentSrc||cover?.src||null,
      adult_cover_placeholder:!!cover && /thumb_adult/i.test(cover.src),
      introduction_list:text(intro), list_text_raw:clean(card.innerText)});
  }
  const dates = [...new Set([...document.querySelectorAll('span.pl-2.font-bold')]
    .filter(e=>!e.closest('li')).map(text).filter(s=>/^\d{4}\.\d{2}\.\d{2}$/.test(s)))];
  return {rows, ranking_date:dates.length===1?dates[0]:null, date_candidates:dates,
    page_title:document.title, url:location.href};
})---"
LIST_CALL <- paste0("JSON.stringify((", LIST_JS, ")())")

CAPTURED_JS <- "JSON.stringify(window.__kyCap || [])"
STATUS_JS <- r"---(JSON.stringify((() => { try { const e = performance.getEntriesByType('navigation')[0]; return e && e.responseStatus ? e.responseStatus : null; } catch (e) { return null; } })()))---"
STATE_JS <- "JSON.stringify({host: location.hostname, title: document.title, url: location.href})"
HTML_JS <- "JSON.stringify((document.doctype ? '<!DOCTYPE ' + document.doctype.name + '>' : '') + document.documentElement.outerHTML)"

# '도서정보 탭' 버튼(접근성 이름이 정확히 같은 버튼)이 보이면 누름
TAB_JS <- r"---(JSON.stringify((() => {
  const norm = s => (s || '').replace(/\s+/g, ' ').trim();
  const nameOf = e => {
    const by = e.getAttribute('aria-labelledby');
    if (by) {
      const t = norm(by.split(/\s+/).map(id => { const n = document.getElementById(id); return n ? n.textContent : ''; }).join(' '));
      if (t) return t;
    }
    const l = norm(e.getAttribute('aria-label')); if (l) return l;
    if (e.tagName === 'INPUT') return norm(e.value);
    const t = norm(e.innerText || e.textContent); if (t) return t;
    return norm(e.getAttribute('title'));
  };
  const el = [...document.querySelectorAll('button, [role="button"], input[type="button"], input[type="submit"]')]
    .find(e => nameOf(e) === '도서정보 탭');
  if (!el) return 'none';
  const r = el.getBoundingClientRect(), st = getComputedStyle(el);
  if (!(r.width > 0 && r.height > 0) || st.visibility === 'hidden') return 'hidden';
  el.scrollIntoView({block: 'center'});
  el.click();
  return 'clicked';
})()))---"

js_string <- function(s) as.character(jsonlite::toJSON(s, auto_unbox = TRUE))
# 해당 구역이 보이면 화면을 그 위치로 내림 (늦게 뜨는 소개·목차 불러오기)
scroll_js <- function(css) sprintf(r"---(JSON.stringify((sel => { const e = document.querySelector(sel); if (!e) return false; const r = e.getBoundingClientRect(), st = getComputedStyle(e); if (!(r.width > 0 && r.height > 0) || st.visibility === 'hidden') return false; e.scrollIntoView({block: 'center', inline: 'nearest'}); return true; })(%s)))---", js_string(css))
has_selector_js <- function(css) sprintf("JSON.stringify(!!document.querySelector(%s))", js_string(css))

find_browser <- function(path = NULL) {
  if (!is.null(path) && nzchar(path)) {
    if (!file.exists(path)) stop("browser_executable 경로에 파일이 없습니다: ", path)
    return(path)
  }
  env <- Sys.getenv("CHROMOTE_CHROME")
  if (nzchar(env)) return(env)
  p <- tryCatch(chromote::find_chrome(), error = function(e) NULL)
  if (is.character(p) && length(p) == 1 && nzchar(p) && file.exists(p)) return(p)
  cands <- c(file.path(Sys.getenv(c("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA")), "Google/Chrome/Application/chrome.exe"),
             file.path(Sys.getenv(c("PROGRAMFILES(X86)", "PROGRAMFILES")), "Microsoft/Edge/Application/msedge.exe"),
             "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
             "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
             "/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser", "/usr/bin/microsoft-edge")
  hit <- cands[!startsWith(cands, "/Google") & !startsWith(cands, "/Microsoft") & file.exists(cands)]
  if (length(hit)) return(hit[1])
  stop("크롬이나 엣지를 찾지 못했습니다. CFG$browser_executable 에 실행 파일(chrome.exe 또는 msedge.exe) 경로를 넣어 주세요.")
}

# 브라우저 한 탭을 열고, 수집에 필요한 동작(goto / eval_json / state / html / close)만 묶어서 돌려줌
chromote_page <- function(config) {
  if (!requireNamespace("chromote", quietly = TRUE))
    stop("chromote 패키지가 없습니다. install.packages(\"chromote\") 후 다시 실행하세요.")
  path <- find_browser(config$browser_executable)
  args <- tryCatch(chromote::get_chrome_args(), error = function(e) c("--disable-gpu", "--no-sandbox", "--disable-dev-shm-usage"))
  args <- unique(c(args, "--lang=ko-KR"))
  cm <- chromote::Chromote$new(browser = chromote::Chrome$new(path = path, args = args))
  # auto_events = FALSE: Page 도메인을 한 번 켜 두고 끄지 않음 (끄면 API 가로채기 스크립트가 지워짐)
  b <- tryCatch(chromote::ChromoteSession$new(parent = cm, width = 1440, height = 1100, auto_events = FALSE),
                error = function(e) { try(cm$close(), silent = TRUE); stop(e) })
  b$Page$enable()
  ua <- tryCatch(b$Browser$getVersion()$userAgent, error = function(e) NULL)
  if (is.character(ua) && length(ua) == 1) {
    ua <- sub("HeadlessChrome", "Chrome", ua, fixed = TRUE)
    r <- try(b$Emulation$setUserAgentOverride(userAgent = ua, acceptLanguage = ACCEPT_LANG), silent = TRUE)
    if (inherits(r, "try-error")) try(b$Network$setUserAgentOverride(userAgent = ua, acceptLanguage = ACCEPT_LANG), silent = TRUE)
  }
  try(b$Emulation$setLocaleOverride(locale = "ko-KR"), silent = TRUE)
  try(b$Emulation$setTimezoneOverride(timezoneId = "Asia/Seoul"), silent = TRUE)
  b$Page$addScriptToEvaluateOnNewDocument(source = CAPTURE_JS)

  eval_json <- function(expr, timeout = 30) {
    res <- b$Runtime$evaluate(expression = expr, returnByValue = TRUE, awaitPromise = TRUE, timeout_ = timeout)
    if (!is.null(res$exceptionDetails)) {
      ex <- res$exceptionDetails
      stop("브라우저 스크립트 오류: ", ex$exception$description %||% ex$text %||% "알 수 없음")
    }
    v <- res$result$value
    if (is.null(v)) return(NULL)
    jsonlite::parse_json(v, simplifyVector = FALSE)
  }
  goto <- function(url, timeout = 60) {
    loaded <- promises::then(b$Page$domContentEventFired(wait_ = FALSE, timeout_ = timeout),
                             onFulfilled = function(value) TRUE, onRejected = function(err) FALSE)
    nav <- b$Page$navigate(url = url, timeout_ = timeout)
    if (!is.null(nav$errorText) && nzchar(nav$errorText)) stop("페이지를 열지 못했습니다: ", nav$errorText)
    if (!isTRUE(b$wait_for(loaded))) stop(sprintf("페이지 로딩 시간 초과(%g초): %s", timeout, url))
    st <- tryCatch(eval_json(STATUS_JS), error = function(e) NULL)
    list(status = if (is.numeric(st) && length(st) == 1 && st > 0) st else NULL)
  }
  list(goto = goto, eval_json = eval_json,
       state = function() eval_json(STATE_JS) %||% list(),
       html = function() eval_json(HTML_JS, timeout = 60) %||% "",
       close = function() { try(b$close(), silent = TRUE); try(cm$close(), silent = TRUE); invisible(NULL) })
}


# 6. 수집 ------------------------------------------------------
access_blocked <- function(msg) py_error("AccessBlocked", msg)
login_required <- function(msg) py_error("LoginRequired", msg)
is_stop_condition <- function(e) inherits(e, c("AccessBlocked", "LoginRequired"))
exc_text <- function(e) {
  if (inherits(e, "interrupt")) return("KeyboardInterrupt: 사용자가 중단함")
  cls <- if (inherits(e, "simpleError")) "Error" else class(e)[1]
  paste0(cls, ": ", conditionMessage(e))
}

page_url <- function(base, page_no) {
  frag <- ""; if (grepl("#", base, fixed = TRUE)) { frag <- sub("^[^#]*", "", base); base <- sub("#.*$", "", base) }
  q <- ""; if (grepl("?", base, fixed = TRUE)) { q <- sub("^[^?]*\\?", "", base); base <- sub("\\?.*$", "", base) }
  pairs <- if (nzchar(q)) strsplit(q, "&", fixed = TRUE)[[1]] else character()
  pairs <- pairs[nzchar(pairs)]
  keys <- sub("=.*$", "", pairs)
  idx <- which(keys == "page")
  if (length(idx)) { pairs[idx[1]] <- paste0("page=", page_no); if (length(idx) > 1) pairs <- pairs[-idx[-1]] }
  else pairs <- c(pairs, paste0("page=", page_no))
  paste0(base, "?", paste(pairs, collapse = "&"), frag)
}

check_access <- function(page, status = NULL) {
  if (!is.null(status) && is.numeric(status) && status %in% c(401, 403, 429))
    stop(access_blocked(sprintf("HTTP %d: 접근 제한. 현재까지 저장하고 중단합니다.", as.integer(status))))
  st <- page$state()
  if (startsWith(st[["host"]] %||% "", "mmbr.")) stop(login_required("로그인/연령 확인이 필요한 상품입니다."))
  title <- tolower(st[["title"]] %||% "")
  for (k in c("access denied", "captcha", "robot check", "just a moment"))
    if (grepl(k, title, fixed = TRUE)) stop(access_blocked("접근 확인 화면: 현재까지 저장하고 중단합니다."))
  invisible(TRUE)
}

# 지금 페이지가 받은 목록 API 응답 중 n페이지 것만
read_captured <- function(page, n) {
  out <- list()
  for (it in page$eval_json(CAPTURED_JS) %||% list()) {
    if (!is_dict(it) || !identical(as.character(it[["page"]] %||% ""), as.character(n))) next
    st <- suppressWarnings(as.numeric(it[["status"]] %||% 0))
    if (st %in% c(401, 403, 429)) { out[[length(out) + 1]] <- list(blocked = st); next }
    if (st >= 200 && st < 300 && is.character(it[["body"]])) {
      body <- tryCatch(jsonlite::parse_json(it[["body"]], simplifyVector = FALSE), error = function(e) NULL)
      if (is_dict(body)) out[[length(out) + 1]] <- list(payload = body, response_url = it[["url"]])
    }
  }
  out
}

load_ranking_page <- function(page, n, config, out, phase = "list") {
  url <- page_url(config$list_url, n)
  raw_file <- function(kind) file.path(out, "raw", sprintf("%s_%02d_%s.json", phase, as.integer(n), kind))
  last_error <- NULL
  for (attempt in seq_len(config$attempts)) {
    stamp <- now_kst()
    res <- tryCatch({
      nav <- page$goto(url, timeout = config$timeout_ms / 1000)
      check_access(page, nav$status)
      deadline <- Sys.time() + min(30, config$timeout_ms / 1000)
      context <- list(page_no = n, fetched_at = stamp, list_url = config$list_url)
      found <- NULL
      while (Sys.time() < deadline) {
        for (item in read_captured(page, n)) {
          if (!is.null(item$blocked)) stop(access_blocked(sprintf("목록 API HTTP %d", as.integer(item$blocked))))
          rows <- tryCatch({
            rows <- parse_ranking_json(item$payload, c(context, list(response_url = item$response_url)))
            validate_ranking_page(rows, n, config$per_page)
            if (endsWith(sub("/+$", "", url_path(config$list_url)), "/47") &&
                any(vapply(rows, function(r) truthy(r[["subcategory_code"]]) && !startsWith(py_str(r[["subcategory_code"]]), "47"), logical(1))))
              stop(py_error("ValueError", "만화(47) 이외 분야의 목록 응답이 감지되었습니다."))
            rows
          }, error = function(e) { if (is_stop_condition(e)) stop(e); last_error <<- e; NULL })
          if (is.null(rows)) next
          dump_json(raw_file("api"), c(item, list(fetched_at = stamp)))
          # 재검증은 API에서 검증한 순위, 상품번호, 기준일만 대조합니다.
          if (phase == "recheck") return(rows)
          # DOM 글자와 표시값도 상품 ID로 연결하여 보존 (원 API 값은 덮어쓰지 않음)
          snap <- tryCatch({
            want <- vapply(rows, function(r) r[["product_id"]], "")
            for (k in 1:7) {                              # 카드가 화면에 그려질 때까지 최대 3초
              s <- page$eval_json(LIST_CALL)
              got <- vapply(Filter(is_dict, as_arr(as_dict(s)[["rows"]])), function(x) py_str(x[["product_id"]] %||% ""), "")
              if (all(want %in% got) || k == 7) break
              Sys.sleep(0.5)
            }
            dump_json(raw_file("dom"), s)
            as_dict(s)
          }, error = function(e) {
            w <- substr(exc_text(e), 1, 300)
            for (i in seq_along(rows)) rows[[i]] <<- set_field(rows[[i]], "list_dom_warning", w)
            list(rows = list())
          })
          dom_rows <- Filter(is_dict, as_arr(snap[["rows"]]))
          dom_ids <- vapply(dom_rows, function(x) if (is.null(x[["product_id"]])) "\001None" else py_str(x[["product_id"]]), "")
          for (i in seq_along(rows)) {
            hit <- which(dom_ids == (rows[[i]][["product_id"]] %||% "\001None"))
            dom <- if (length(hit)) dom_rows[[max(hit)]] else EMPTY_DICT
            r <- rows[[i]]
            r <- set_field(r, "list_text_raw", dom[["list_text_raw"]])
            r <- set_field(r, "list_review_count_dom", dom[["review_count_list"]])
            r <- set_field(r, "list_review_score_dom_raw", dom[["rating_list"]])
            r <- set_field(r, "list_review_score_dom", normalize_score(dom[["rating_list"]], dom[["review_count_list"]]))
            r <- set_field(r, "list_cover_url", dom[["cover_url_list"]])
            r <- set_field(r, "list_badges_text", dom[["badges"]])
            r <- set_field(r, "rank_change_raw", dom[["rank_change_raw"]])
            rows[[i]] <- r
          }
          found <- rows
          break
        }
        if (!is.null(found)) break
        # API 응답을 먼저 기다린 뒤(10초), 명시적인 순위 배지가 있는 화면 목록만 대체로 허용
        if (Sys.time() >= deadline - 20) {
          snap <- page$eval_json(LIST_CALL)
          rows <- tryCatch({
            rows <- parse_ranking_dom(snap, context)
            validate_ranking_page(rows, n, config$per_page)
            dump_json(raw_file("dom"), snap)
            rows
          }, error = function(e) { last_error <<- e; NULL })
          if (!is.null(rows)) { found <- rows; break }
        }
        check_access(page)
        Sys.sleep(0.6)
      }
      if (phase == "recheck" && is.null(found) && is.null(last_error))
        stop(py_error("KyoboPageTimeout", "목록 데이터 응답 시간 초과"))
      if (is.null(found)) stop(py_error("ValueError", if (!is.null(last_error)) conditionMessage(last_error) else "목록 데이터를 확인하지 못했습니다."))
      found
    }, error = function(e) { if (is_stop_condition(e)) stop(e); e })
    if (!inherits(res, "condition")) return(res)
    if (phase == "recheck" && (inherits(res, "KyoboPageTimeout") ||
        grepl("^(페이지 로딩 시간 초과|Promise timed out|Chromote: timed out|Timed out waiting for )",
              conditionMessage(res), ignore.case = TRUE)))
      stop(py_error("KyoboPageTimeout", "목록 재확인 대기 시간 초과"))
    last_error <- res
    if (attempt < config$attempts) Sys.sleep(config$delay_seconds * 2)
  }
  stop(py_error("RuntimeError", sprintf("목록 %d페이지 실패: %s", as.integer(n), conditionMessage(last_error))))
}

wait_selector <- function(page, css, timeout) {
  t_end <- Sys.time() + timeout
  repeat {
    ok <- tryCatch(isTRUE(page$eval_json(has_selector_js(css))), error = function(e) FALSE)
    if (ok || Sys.time() >= t_end) return(ok)
    Sys.sleep(0.25)
  }
}

load_book <- function(page, pid, config, out) {
  last_error <- NULL; last_record <- NULL
  t <- config$timeout_ms / 1000
  for (attempt in seq_len(config$attempts)) {
    res <- tryCatch({
      nav <- page$goto(sprintf(DETAIL_URL, pid), timeout = t)
      check_access(page, nav$status)
      wait_selector(page, "h1", min(t, 15))
      try(page$eval_json(TAB_JS, timeout = 10), silent = TRUE)
      # 소개·목차 구역은 아래로 내려갔을 때 불러와질 수 있음
      for (sel in c("#bookBasicInfo", "#bookCategory", "#bookIntro", "#bookDescription", "#contentTable", "#detailInfo", "#publisherReview")) {
        if (tryCatch(isTRUE(page$eval_json(scroll_js(sel), timeout = 10)), error = function(e) FALSE)) Sys.sleep(0.35)
      }
      Sys.sleep(0.8)
      check_access(page)
      html <- page$html()
      if (isTRUE(config$save_raw_html)) write_gz(file.path(out, "raw", paste0(pid, ".html.gz")), html)
      rec <- parse_detail(html, pid)
      rec <- set_field(rec, "detail_http_status", nav$status)
      rec <- set_field(rec, "detail_fetched_at", now_kst())
      rec <- set_field(rec, "raw_detail_file", if (isTRUE(config$save_raw_html)) sprintf("raw/%s.html.gz", pid) else NULL)
      rec
    }, error = function(e) { if (is_stop_condition(e)) stop(e); e })
    if (inherits(res, "condition")) {
      last_error <- res
    } else {
      last_record <- res
      if (identical(res[["detail_status"]], "ok")) return(res)
      last_error <- py_error("ValueError", "상세 상품 ID/기본정보 확인 불완전")
    }
    if (attempt < config$attempts) Sys.sleep(config$delay_seconds * 2)
  }
  rec <- last_record %||% list(product_id = pid, detail_status = "failed", detail_fetched_at = now_kst())
  set_field(rec, "detail_error", substr(conditionMessage(last_error), 1, 1000))
}


# 드라이브에서 받은 진행 상태(RDS) 확인
read_state <- function(path, config) {
  s <- tryCatch(readRDS(path), error = function(e) NULL)
  if (!is.list(s) || !is.list(s$manifest))
    stop("드라이브의 진행 상태 파일(RDS)을 읽을 수 없습니다: ", basename(path), call. = FALSE)
  m <- s$manifest
  if (!identical(m[["source"]], config$list_url) || !isTRUE(as.numeric(m[["target_n"]]) == config$top_n))
    stop("저장된 진행 상태의 수집 주소/범위가 지금 설정과 다릅니다: ", basename(path), call. = FALSE)
  s$ranking <- s$ranking %||% list()
  if (!length(s$details)) s$details <- EMPTY_DICT
  s$errors <- s$errors %||% list()
  s$detail_tries <- s$detail_tries %||% list()
  s$previous_partial <- s$previous_partial %||% list()
  s
}
# 실제 불일치와 시간 초과를 구분합니다. 모든 페이지의 기록이 있어야 보류 상태로 이어받습니다.
unconfirmed_pages <- function(manifest) {
  pages <- which(manifest[["recheck_pages"]] == "TIMEOUT")
  if (length(pages)) paste(pages, collapse = ",") else "NONE"
}

validate_initial_pages <- function(rows, m, config) {
  if (!isTRUE(validate_snapshot(rows, config$top_n)$complete) ||
      !identical(m$ranking_date, rows[[1L]]$ranking_date) ||
      !identical(as.character(m$scrape_date), m$base_date))
    stop("최초 순위의 누락, 중복 또는 기준일을 확인하세요.")
  for (n in seq_len(ceiling(config$top_n / config$per_page))) {
    chunk <- Filter(function(r) ceiling(r$rank / config$per_page) == n, rows)
    validate_ranking_page(chunk, n, config$per_page)
  }
  TRUE
}

ranking_ready <- function(ranking, manifest, config) {
  if (!isTRUE(validate_snapshot(ranking, config$top_n)$complete)) return(FALSE)
  state <- manifest[["ranking_recheck"]] %||% ""
  if (identical(state, "PASS")) return(TRUE)
  if (identical(state, "SKIPPED")) return(!isTRUE(config$verify_all_pages))
  flags <- manifest[["recheck_pages"]]
  identical(state, "UNCONFIRMED") && identical(manifest$ranking_status, "UNCONFIRMED") &&
    is.character(flags) && length(flags) == ceiling(config$top_n / config$per_page) &&
    all(flags %in% c("MATCH", "TIMEOUT")) && any(flags == "TIMEOUT") &&
    validate_initial_pages(ranking, manifest, config)
}
# 이 책의 상세정보는 끝났는지: 정상 / 로그인 필요 / (상세 받지 않음 설정) / max_detail_tries번 받아 봐도 불완전(failed·partial)
#  (차단으로 못 받은 것은 횟수에 넣지 않음)
detail_done <- function(d, tries, config) {
  st <- (d %||% EMPTY_DICT)[["detail_status"]] %||% "pending"
  st %in% c("ok", "login_required") || (identical(st, "skipped") && !isTRUE(config$collect_details)) ||
    (tries %||% 0) >= config$max_detail_tries
}
details_left <- function(ranking, details, tries, config)
  sum(!vapply(ranking, function(r) { pid <- r[["product_id"]]; detail_done(details[[pid]], tries[[pid]], config) }, logical(1)))

# 드라이브의 같은 기준일 엑셀이 정상적으로 열리고 완성 자료인지
#  엑셀은 그 주 수집을 다 마쳤을 때만 만들므로, data 시트가 열리고 1~top_n위가 한 줄씩 다 있으면 완성으로 봅니다.
#  (예전 7개 시트 엑셀도 data 시트로 똑같이 확인합니다)
excel_complete <- function(name, config) {
  if (is.null(tryCatch(remote_find(REL$kyobo_raw, name), error = function(e) NULL))) return(FALSE)
  lp <- tryCatch(pull(REL$kyobo_raw, name), error = function(e) NULL)
  d <- if (is.null(lp)) NULL else tryCatch(read_sheet(lp, "data"), error = function(e) NULL)
  if (is.null(d) || !"rank" %in% names(d)) {
    cat("※ 드라이브의", name, "을(를) 열 수 없어 진행 상태(RDS)로 다시 확인합니다.\n")
    return(FALSE)
  }
  rk <- suppressWarnings(as.numeric(d$rank))
  nrow(d) == config$top_n && !anyNA(rk) && !anyDuplicated(rk) && setequal(rk, seq_len(config$top_n))
}

# 누적 패널(kyobo_top100_panel.xlsx): 드라이브 kyobo_rawdata 의 주차 엑셀(data 시트)을 모아 갱신
#  (주차 = 맨 앞 base_date 열, 예: 2026-12-10. 같은 주차를 다시 넣으면 그 주차 행을 바꿔 넣음)
#  (파일이 너무 커지지 않게 원문 JSON 열(이름이 _json 으로 끝나는 열)은 패널에서 뺌 → 주차 엑셀과 RDS에는 그대로 있음)
kyobo_panel <- function() update_panel(
  REL$kyobo_raw, "^kyobo_top100_\\d{6}\\.xlsx$", "kyobo_top100_panel.xlsx", "base_date",
  week_of_name = function(f) format(as.Date(sub("^kyobo_top100_(\\d{6})\\.xlsx$", "\\1", f), "%y%m%d")),
  prep = function(d, wk) cbind(data.frame(base_date = rep(wk, nrow(d)), stringsAsFactors = FALSE),
                               d[, !grepl("_json$", names(d)), drop = FALSE]),
  summarize = function(p) {
    col <- function(x, k) if (k %in% names(x)) x[[k]] else rep(NA, nrow(x))
    do.call(rbind, lapply(split(p, p$base_date), function(x) data.frame(
      base_date = x$base_date[1], ranking_date = as.character(col(x, "ranking_date")[1]), ranked = nrow(x),
      with_title = sum(!is.na(col(x, "title_final"))), details_ok = sum(col(x, "detail_status") %in% "ok"),
      stringsAsFactors = FALSE)))
  })

kyobo_log <- function(...) {
  cat("[", kst_now(), " KST] ", paste0(...), "\n", sep = "")
  flush(stdout())
}

# 하위 R 프로세스에서는 드라이브에 접근하지 않습니다.
# 브라우저 종료 시 지연되더라도 먼저 받은 결과 또는 오류를 잃지 않도록 기록합니다.
recheck_worker <- function(input) {
  req <- readRDS(input)
  stopifnot(identical(req$version, VERSION))
  page <- chromote_page(req$config)
  on.exit(try(page$close(), silent = TRUE), add = TRUE)
  if (!file.create(req$started)) stop("재검증 시작을 기록하지 못했습니다.")
  answer <- tryCatch({
    rows <- load_ranking_page(page, req$n, req$config, req$out, phase = "recheck")
    list(rows = rows)
  }, error = function(e) list(kind = class(e)[1L], message = conditionMessage(e)))
  saveRDS(answer, req$result)
}

isolated_page <- function(n, config, out) {
  dir <- tempfile("kyobo-verify-")
  if (!dir.create(dir, mode = "0700")) stop("재검증 임시 폴더 생성 실패")
  on.exit(unlink(dir, recursive = TRUE), add = TRUE)
  input <- file.path(dir, "request.rds")
  result <- file.path(dir, "page.rds")
  started <- file.path(dir, "started")
  saveRDS(list(config = config, n = n, out = out, started = started,
               result = result, version = VERSION), input)
  expr <- paste("options(kyobo.no_autorun=TRUE); a <- commandArgs(TRUE);",
                "source(a[1L], encoding='UTF-8'); recheck_worker(a[2L])")
  child <- processx::run(file.path(R.home("bin"), "Rscript"),
                         c("--vanilla", "-e", expr, config$recheck_script, input),
                         timeout = config$recheck_seconds, cleanup_tree = TRUE,
                         error_on_status = FALSE, windows_hide_window = TRUE)
  if (file.exists(result)) {
    a <- readRDS(result)
    if (!is.null(a$kind)) stop(py_error(a$kind, a$message))
    if (!is.list(a$rows) || !length(a$rows)) stop("재검증 응답이 올바르지 않습니다.")
    return(a$rows)
  }
  if (isTRUE(child$timeout) && file.exists(started))
    stop(py_error("KyoboPageTimeout", "페이지 요청 시간 초과"))
  stop(sprintf("재검증 %d페이지 실행 실패 (R/Chrome 시작 또는 비정상 종료, 상태 %s)",
               n, child$status))
}

recheck_page <- function(page, n, config, out, isolated, live) {
  config$attempts <- 1L  # 재시도는 여기서 한 번만 수행합니다.
  for (attempt in 1:2) {
    if (!live()) stop(py_error("DayOver", "순위 재검증 가능 시간 경과"))
    kyobo_log("재검증 ", n, "페이지 시작 | 시도 ", attempt, "/2")
    rows <- tryCatch({
      if (isolated) isolated_page(n, config, out)
      else load_ranking_page(page, n, config, out, phase = "recheck")
    }, KyoboPageTimeout = function(e) e)
    if (!live()) stop(py_error("DayOver", "목요일 자정 이후 응답을 사용하지 않습니다."))
    if (!inherits(rows, "KyoboPageTimeout")) {
      validate_ranking_page(rows, n, config$per_page)
      return(rows)
    }
    kyobo_log("재검증 ", n, "페이지 시간 초과 | 시도 ", attempt, "/2")
    if (attempt == 1L) Sys.sleep(config$delay_seconds * 2)
  }
  NULL
}

# 순위, 상품번호, 교보 기준일을 모두 비교합니다.
rank_signature <- function(rows) {
  unname(vapply(rows, function(r) paste(py_str(r[["rank"]]), r[["product_id"]], r[["ranking_date"]]), ""))
}

run <- function(config = CFG, page_factory = chromote_page) {
  stage <- config$stage %||% "all"
  stopifnot(stage %in% c("all", "snapshot", "verify", "detail"))
  ranks_only <- stage %in% c("snapshot", "verify")
  if (stage != "all" && !isTRUE(config$verify_all_pages)) stop("분리 실행에는 순위 재확인이 필요합니다.")
  if (!is.numeric(config$top_n) || !(config$top_n >= 1 && config$top_n <= 100) || config$per_page != 20)
    stop("현재 검증 범위는 만화 일간 1~100위, 페이지당20권입니다.")
  if (config$delay_seconds < 1.5 || config$attempts < 1)
    stop("delay_seconds는1.5이상, attempts는1이상으로 설정하세요.")
  bd <- resolve_base_date(BASE_DATE, NEW_WAVE_DAYS)
  base <- bd$date
  stem <- output_stem(config, base)
  rds_name <- paste0(stem, ".rds"); xlsx_name <- paste0(stem, ".xlsx")
  rds_local <- local_file(REL$kyobo_rds, rds_name); xlsx_local <- local_file(REL$kyobo_raw, xlsx_name)
  out <- file.path(LOCAL_DIR, "kyobo", "work", stem)              # 목록·상품 원문(raw)은 내 컴퓨터에만 보관
  check_old_base(bd)
  if (!isTRUE(config$drive_connected)) drive_connect()
  flush_pending(c(REL$kyobo_rds, REL$kyobo_raw))                  # 지난번에 못 올린 사본이 있으면 먼저 올림
  cat(sprintf("교보문고 만화 Top%d | 기준일 %s(%s) | 오늘 %s(%s) 한국시간\n", as.integer(config$top_n),
              format(base), wday_ko(base), format(kst_today()), wday_ko(kst_today())))
  next_hint <- if (bd$auto) sprintf(" 다음 주차는 %s(목)에 시작합니다.", format(base + 7)) else " BASE_DATE를 \"auto\"로 되돌려 두세요."
  result <- list(status = NA_character_, base_date = format(base), data = NULL, manifest = NULL, xlsx = NULL)
  finish <- function(status) {
    if (!ranks_only && status %in% c("COMPLETE", "DONE", "EXCEL_ONLY")) kyobo_panel()
    result$drive_ok <- drive_report()
    result$status <- status
    invisible(result)
  }

  # (1) 같은 기준일 엑셀이 정상이고 완성 자료면 → 완료 (5일이 지났어도 다시 받지 않음)
  if (excel_complete(xlsx_name, config)) {
    cat(sprintf("이 주차는 이미 완료되었습니다: %s/%s → 다시 받지 않습니다.%s\n", REL$kyobo_raw, xlsx_name, next_hint))
    return(finish("DONE"))
  }
  # (2) 드라이브에서 이 기준일의 진행 상태(RDS)를 읽음
  rp <- pull(REL$kyobo_rds, rds_name)
  saved <- if (!is.null(rp)) read_state(rp, config) else NULL
  if (!is.null(saved) && !identical(saved$manifest$base_date, format(base)))
    stop("기존 RDS의 목요일이 다릅니다. 덮어쓰지 않습니다.")
  ranking <- saved$ranking %||% list(); details <- saved$details %||% EMPTY_DICT; errors <- saved$errors %||% list()
  tries <- saved$detail_tries %||% list(); previous <- saved$previous_partial %||% list()
  manifest <- saved$manifest %||% list(version = VERSION, started_at = now_kst(), ranking_recheck = "NOT_DONE",
                                       source = config$list_url, target_n = config$top_n, timezone = "Asia/Seoul",
                                       note = "상품별 순위. 권·특별판·세트를 임의 통합하지 않음. 결측은0이 아님. 리뷰 집계 출처별 별도 보존.",
                                       scrape_date = format(base))
  manifest$base_date <- format(base)

  checkpoint <- function(sync = FALSE) {                # 1권마다 내 컴퓨터 사본, sync = TRUE면 드라이브에도
    state <- list(ranking = ranking, details = details, errors = errors, manifest = manifest,
                  detail_tries = tries, previous_partial = previous)
    dir.create(dirname(rds_local), recursive = TRUE, showWarnings = FALSE)
    tmp <- paste0(rds_local, ".tmp")
    saveRDS(state, tmp)
    if (!safe_replace(tmp, rds_local)) stop("임시 RDS를 교체할 수 없습니다.", call. = FALSE)
    if (sync) {
      n <- length(ranking)
      kyobo_log("RDS 저장 시작 | 순위 ", n, " | 재검증 ", manifest$ranking_recheck, " | 상세 ", length(details))
      if (!isTRUE(push(REL$kyobo_rds, rds_name, guard = TRUE)))
        stop("드라이브 RDS 동기화 실패. 마지막 저장본을 보존합니다.", call. = FALSE)
      kyobo_log("RDS 저장 완료 | ", rds_name, " | 순위 ", n, " | 재검증 ", manifest$ranking_recheck)
    }
    invisible(TRUE)
  }
  complete_now <- function() ranking_ready(ranking, manifest, config) && details_left(ranking, details, tries, config) == 0
  write_excel <- function() {                           # 다 받았을 때만: 주차 엑셀 → 드라이브
    m <- set_field(manifest, "collection_status", "COMPLETE")
    res <- tryCatch(export_results(ranking, details, m, errors, config, xlsx = xlsx_local),
                    error = function(e) { cat("※", conditionMessage(e), "\n"); NULL })
    if (is.null(res)) { DRV$failed <- unique(c(DRV$failed, file.path(REL$kyobo_raw, xlsx_name))); return(NULL) }
    manifest <<- res$manifest
    checkpoint(sync = TRUE)
    ok <- push(REL$kyobo_raw, xlsx_name, guard = TRUE)
    cat(sprintf("엑셀: %s/%s%s\n", REL$kyobo_raw, xlsx_name,
                if (DRV$off) "" else if (ok) " (구글 드라이브에 저장)" else paste0("  → 드라이브 저장 실패, 내 컴퓨터 사본: ", xlsx_local)))
    res
  }

  # (3) 완성된 RDS만 있고 엑셀이 없으면 → 엑셀만 다시 만듦
  if (stage != "all" && !is.null(saved) && identical(manifest$ranking_recheck, "SKIPPED"))
    stop("재검증 생략본은 자동으로 확정하지 않습니다.")
  if (!ranks_only && !is.null(saved) && complete_now()) {
    cat("진행 상태(RDS)는 완성되어 있는데 엑셀이 없어 엑셀만 다시 만듭니다.\n")
    res <- write_excel()
    result$data <- res$data; result$manifest <- manifest; result$xlsx <- res$xlsx
    return(finish(if (is.null(res)) "EXCEL_FAILED" else "EXCEL_ONLY"))
  }
  # (4) 목요일로부터 NEW_WAVE_DAYS일이 지났으면 자동으로 이어받지 않음
  if (bd$expired) {
    if (is.null(saved)) cat(sprintf("지난 목요일(%s) 주차의 교보문고 자료가 없습니다. 새 주차는 %s(목)에 이 파일을 실행하면 시작합니다.\n",
                                    format(base), format(base + 7)))
    else cat(sprintf(paste0("지난 목요일(%s) 주차가 아직 끝나지 않았지만, 목요일로부터 %d일이 지나 자동으로 이어받지 않습니다.\n",
                            "  - 마저 받으려면 설정에서 BASE_DATE <- \"%s\" 로 바꿔 실행하세요 (남은 상세정보만 받음).\n",
                            "  - 새 주차는 %s(목)에 BASE_DATE <- \"auto\" 그대로 실행하면 시작합니다.\n"),
                     format(base), NEW_WAVE_DAYS, format(base), format(base + 7)))
    return(finish("EXPIRED"))
  }
  # (5) 순위(목록)는 기준일(목) 당일에만 받음
  live <- function() live_ok(base)
  rank_ok <- ranking_ready(ranking, manifest, config)
  if (!rank_ok && identical(manifest$ranking_recheck, "UNCONFIRMED"))
    stop("보류된 순위의 검증 기록이 불완전합니다. 원본을 보존합니다.")
  if (rank_ok && ranks_only) {
    kyobo_log("기존 순위를 유지합니다 | 재검증 ", manifest$ranking_recheck)
    return(finish("RANK_READY"))
  }
  if (!rank_ok && stage == "detail") stop("순위 미확정. 상세 수집을 중지합니다.")
  pending <- !rank_ok && identical(manifest$ranking_recheck, "NOT_DONE") &&
    isTRUE(validate_snapshot(ranking, config$top_n)$complete)
  if (stage == "verify" && !pending) stop("재검증할 100건의 RDS가 없습니다.")
  if (pending && stage == "snapshot") {
    kyobo_log("미검증 100건을 보존하고 재검증 단계로 넘깁니다.")
    return(finish("SNAPSHOT"))
  }
  if (!rank_ok && !live()) {
    if (is.null(saved)) cat(sprintf(paste0("기준일 %s의 교보문고 순위가 없습니다. 순위는 기준일(목) 당일에만 받으므로 이 주차는 새로 받을 수 없습니다.\n",
                                           "  → 다음 목요일에 실행하세요.\n"), format(base)))
    else cat("기준일(목)에 순위(목록)를 끝까지 확보하지 못한 채 목요일이 지났습니다 → 이 주차의 순위는 더 받을 수 없습니다 (받은 것은 RDS에 보존).\n")
    return(finish("NO_RANKING"))
  }
  if (!is.null(saved)) {
    manifest$resumed_at <- now_kst()
    if (rank_ok) cat("저장된 순위 기준일 유지:", manifest[["ranking_date"]] %||% "None", "| 기준일:", format(base),
                     "| 남은 상세정보만 이어받습니다.\n")
  }
  if (!rank_ok && !pending && length(ranking)) {
    # 미완성 목록은 다른 시점 것과 이어붙이지 않고, 오늘(목) 목록을 새로 받습니다 (이전 것은 RDS에 보관)
    previous[[length(previous) + 1]] <- list(saved_at = now_kst(), ranking = ranking, details = details, manifest = manifest)
    ranking <- list(); details <- EMPTY_DICT; tries <- list()
    manifest$ranking_recheck <- "NOT_DONE"
    manifest$ranking_frozen_at <- NULL
    manifest$recheck_pages <- NULL
    manifest$ranking_status <- "PARTIAL"
    manifest$ranking_restarted_at <- now_kst()
    cat("저장된 순위(목록)가 미완성이어서 오늘 순위를 처음부터 다시 받습니다 (이전 것은 RDS에 보관).\n")
  }
  manifest$run_state <- "RUNNING"                      # 끝나면 FINISHED / 멈추면 INTERRUPTED
  manifest$version <- VERSION
  dir.create(file.path(out, "raw"), recursive = TRUE, showWarnings = FALSE)
  add_error <- function(stage, item, e) {
    errors[[length(errors) + 1]] <<- list(stage = stage, product_or_page = item,
                                          error = substr(exc_text(e), 1, 1500), time = now_kst())
  }
  cat("내 컴퓨터 작업 폴더(원문 보관):", out, "\n")
  page <- NULL; since_sync <- 0
  outcome <- tryCatch({
    tryCatch({
      # Actions의 재검증은 페이지마다 단독 프로세스를 사용합니다.
      isolated <- identical(page_factory, chromote_page) && !is.null(config$recheck_script)
      if (stage != "verify" || !isolated) {
        kyobo_log("브라우저 시작 | ", stage)
        page <- page_factory(config)
      }
      if (!length(ranking)) {
        manifest$ranking_status <- "PARTIAL"
        manifest$ranking_recheck <- "NOT_DONE"
        manifest$scrape_date <- today_kst()              # 순위를 긁기 시작한 날 (= 기준일)
        for (n in seq_len(ceiling(config$top_n / config$per_page))) {
          if (!live()) stop(py_error("DayOver", "기준일(목) 자정이 지나 순위를 더 받을 수 없습니다."))
          kyobo_log("목록 ", n, "페이지 요청")
          batch <- load_ranking_page(page, n, config, out)
          if (!live()) stop(py_error("DayOver", "목요일 자정 이후 응답을 사용하지 않습니다."))
          if (length(ranking) && !identical(batch[[1]][["ranking_date"]], ranking[[1]][["ranking_date"]]))
            stop(py_error("ValueError", "수집 중 순위 기준일이 변경되었습니다."))
          prior <- vapply(ranking, function(r) r[["product_id"]], "")
          if (any(vapply(batch, function(r) r[["product_id"]], "") %in% prior))
            stop(py_error("ValueError", "페이지 간 상품 ID 중복. 반복 페이지/순위 변경 가능성"))
          ranking <- c(ranking, Filter(function(r) r[["rank"]] <= config$top_n, batch))
          manifest$ranking_date <- batch[[1]][["ranking_date"]]
          checkpoint(sync = TRUE)
          cat(sprintf("목록 %d페이지: %d/%d권, 기준일 %s\n", n, length(ranking), as.integer(config$top_n), manifest$ranking_date))
          Sys.sleep(config$delay_seconds)
        }
      }
      if (!rank_ok) {
        if (!isTRUE(validate_snapshot(ranking, config$top_n)$complete)) stop(py_error("ValueError", "전체 순위 검증 실패"))
        kyobo_log("최초 순위 1~", config$top_n, "위와 상품 ID, 순위 기준일 검사 통과")
        if (stage != "snapshot") {
          if (isTRUE(config$verify_all_pages)) {
            validate_initial_pages(ranking, manifest, config)
            manifest$recheck_pages <- rep("PENDING", ceiling(config$top_n / config$per_page))
            by_rank <- function(x) x[order(vapply(x, function(r) as.numeric(r[["rank"]]), 0))]
            for (n in seq_along(manifest$recheck_pages)) {
              after <- recheck_page(page, n, config, out, isolated, live)
              before <- Filter(function(r) ceiling(r[["rank"]] / config$per_page) == n, ranking)
              if (is.null(after)) {
                manifest$recheck_pages[n] <- "TIMEOUT"
                kyobo_log("재검증 ", n, "페이지 미확인 | 최초 자료 보존")
              } else if (!identical(rank_signature(by_rank(after)), rank_signature(by_rank(before)))) {
                manifest$recheck_pages[n] <- "MISMATCH"
                manifest$ranking_recheck <- "MISMATCH"
                manifest$ranking_status <- "PARTIAL"
                checkpoint(sync = TRUE)
                stop(py_error("ValueError", sprintf("%d페이지 순위 변경. 최초 자료를 미확정으로 보존했습니다.", n)))
              } else {
                manifest$recheck_pages[n] <- "MATCH"
                kyobo_log("재검증 ", n, "페이지 일치")
              }
              Sys.sleep(config$delay_seconds)
            }
            if (any(manifest$recheck_pages == "TIMEOUT")) {
              manifest$ranking_recheck <- "UNCONFIRMED"
              manifest$ranking_status <- "UNCONFIRMED"
              kyobo_log("최초 순위 사용 | 재검증 미확인 페이지 ", unconfirmed_pages(manifest))
            } else {
              manifest$ranking_recheck <- "PASS"
              manifest$ranking_status <- "COMPLETE"
            }
          } else {
            manifest$ranking_recheck <- "SKIPPED"
          }
          manifest$ranking_frozen_at <- now_kst()
          checkpoint(sync = TRUE)
        }
      }
      if (!ranks_only && isTRUE(config$collect_details)) {
        for (i in seq_along(ranking)) {
          r <- ranking[[i]]; pid <- r[["product_id"]]
          if (detail_done(details[[pid]], tries[[pid]], config)) next
          tryCatch({
            kyobo_log("상세 ", i, "/", length(ranking), " 시작")
            rec <- load_book(page, pid, config, out)
            details[[pid]] <- rec
            tries[[pid]] <- (tries[[pid]] %||% 0) + 1
            if (!identical(rec[["detail_status"]], "ok"))
              add_error("detail", pid, py_error("RuntimeError", rec[["detail_error"]] %||% "상세 미완료"))
          }, LoginRequired = function(e) {
            details[[pid]] <<- list(product_id = pid, detail_status = "login_required",
                                    detail_error = conditionMessage(e), detail_fetched_at = now_kst())
            add_error("detail", pid, e)
          }, AccessBlocked = function(e) {
            details[[pid]] <<- list(product_id = pid, detail_status = "blocked",
                                    detail_error = conditionMessage(e), detail_fetched_at = now_kst())
            add_error("detail", pid, e)
            stop(e)
          }, finally = checkpoint())
          kyobo_log("상세 ", i, "/", length(ranking), " [", details[[pid]][["detail_status"]], "] 완료")
          since_sync <- since_sync + 1
          if (since_sync >= config$drive_sync_every) { checkpoint(sync = TRUE); since_sync <- 0 }
          Sys.sleep(config$delay_seconds)
        }
      } else if (!ranks_only) {
        for (r in ranking) if (is.null(details[[r[["product_id"]]]]))
          details[[r[["product_id"]]]] <- list(product_id = r[["product_id"]], detail_status = "skipped")
      }
    }, finally = {
      if (!is.null(page)) {
        kyobo_log("브라우저 종료 시작 | ", stage)
        tryCatch(page$close(), error = function(e) add_error("browser_close", "", e))
        kyobo_log("브라우저 종료 완료 | ", stage)
      }
    })
    NULL
  }, interrupt = function(e) e, error = function(e) e)
  if (inherits(outcome, "condition")) {
    add_error("run", "", outcome)
    manifest$last_interruption <- exc_text(outcome)
    cat("수집 중단/오류:", manifest$last_interruption, "\n")
  }
  manifest$run_state <- if (inherits(outcome, "condition")) "INTERRUPTED" else "FINISHED"
  if (ranks_only) {
    if (inherits(outcome, "condition")) stop(outcome)
    if (stage == "snapshot") return(finish("SNAPSHOT"))
    if (!ranking_ready(ranking, manifest, config)) stop("순위 검증 결과가 없습니다.")
    return(finish("RANK_READY"))
  }
  if (stage == "detail" && !length(ranking)) stop("읽을 수 있는 순위가 없습니다.")
  if (stage == "detail") checkpoint(sync = TRUE)
  res <- export_results(ranking, details, manifest, errors, config)   # 검증 결과만 manifest에 기록 (엑셀은 다 받았을 때만)
  manifest <- res$manifest
  checkpoint(sync = TRUE)
  left <- details_left(ranking, details, tries, config)
  cat(sprintf("순위 %s %d/%d | 상세 정상 %d/%d | 남은 상세 %d\n", manifest$ranking_status, length(ranking), as.integer(config$top_n),
              as.integer(manifest$details_ok), length(ranking), left))
  if (identical(manifest$ranking_status, "UNCONFIRMED"))
    cat("※ 재검증 시간 초과. 미확인 페이지:", unconfirmed_pages(manifest), "· 최초 순위 유지\n")
  else if (!identical(manifest$ranking_status, "COMPLETE"))
    cat("※ 순위 PARTIAL: 목록 누락/변경/재확인 생략 상태입니다. 연구용 완성자료로 바로 쓰지 마세요.\n")
  result$data <- res$data
  done <- complete_now()
  if (done) {
    w <- write_excel()
    if (!is.null(w)) result$xlsx <- w$xlsx
  }
  result$manifest <- manifest
  until <- base + NEW_WAVE_DAYS - 1
  resume_hint <- if (bd$auto) sprintf("%s(%s)까지 이 파일을 그대로 다시 실행하면 이어서 받습니다 (그 뒤에는 BASE_DATE <- \"%s\").",
                                      format(until), wday_ko(until), format(base))
                 else "이 파일을 그대로 다시 실행하면 이어서 받습니다."
  if (inherits(outcome, "AccessBlocked")) {
    cat(sprintf("\n교보문고가 접근을 막아 멈췄습니다 (%s). 지금까지 받은 것은 저장했습니다.\n→ 기다리지 말고 바로 2번(아마존) 코드를 실행하세요.\n",
                conditionMessage(outcome)))
    if (!ranking_ready(ranking, manifest, config))
      cat("※ 교보문고 순위(목록)를 아직 다 받지 못했습니다. 순위는 오늘(목) 안에만 받을 수 있으니, 2번을 돌린 뒤 오늘 안에 이 1번을 다시 실행하세요.\n")
    else cat("  남은 상세정보는 나중에 이어 받으면 됩니다:", resume_hint, "\n")
  } else if (inherits(outcome, "DayOver")) {
    cat("\n기준일(목) 자정이 지나 교보문고 순위를 끝까지 받지 못했습니다 → 이 주차의 순위는 더 받을 수 없습니다 (받은 것은 RDS에 보존).\n")
  } else if (inherits(outcome, "condition")) {
    if (!ranking_ready(ranking, manifest, config)) cat("※ 순위(목록)를 다 받지 못했습니다. 오늘(목) 안에 이 파일을 다시 실행하세요.\n")
    else cat("이어받기:", resume_hint, "\n")
  } else if (!done) {
    cat("남은 상세정보", left, "권 →", resume_hint, "\n")
  }
  st <- finish(if (done) "COMPLETE" else if (inherits(outcome, "condition")) "INTERRUPTED" else "INCOMPLETE")
  if (done && isTRUE(st$drive_ok)) cat(sprintf("\n기준일 %s 교보문고 수집 완료.%s\n", format(base), next_hint))
  else if (done) cat("\n수집은 끝났지만 구글 드라이브 저장에 실패한 파일이 있어 '완료'로 표시하지 않습니다 (위 안내 참고).\n")
  invisible(st)
}


# 7. 실행 ------------------------------------------------------
#  매주 목요일에 이 파일을 그대로 실행하세요 (끝나면 2번 아마존 코드). 멈췄으면 다시 실행하면 이어서 받습니다.
#  시험 삼아 20위까지만 받아 보려면 위 설정에서 top_n = 20 (파일 이름이 kyobo_top20_… 으로 따로 저장됨)
if (!isTRUE(getOption("kyobo.no_autorun"))) {
  result <- run_safely(run(CFG))     # 오류·Esc로 멈춰도 RStudio 디버거가 열리지 않게
  if (!is.null(result$data) && nrow(result$data)) {
    show_cols <- intersect(c("rank", "title_final", "contributors", "publisher_final", "price_value", "detail_status"), names(result$data))
    print(head(result$data[, show_cols, drop = FALSE], 10))
  }
}
