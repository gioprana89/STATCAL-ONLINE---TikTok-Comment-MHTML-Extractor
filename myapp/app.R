# ============================================================
# STATCAL ONLINE - TikTok Comment MHTML Extractor
# R Shiny / Shinylive-Safe Version | No API Required
# ============================================================
#
# Purpose:
#   Extract TikTok comments from a locally saved .mhtml/.mht file.
#   The application DOES NOT call the TikTok API and DOES NOT
#   scrape the live TikTok website. It parses only content already
#   loaded and stored inside the uploaded browser MHTML snapshot.
#
# Designed from the supplied TikTok MHTML examples:
#   - Hari Selasa ... Pak Bahlil ... TikTok.mhtml
#   - Prabowo Subianto ... TikTok.mhtml
#   - Meninjau Progres Penataan Pesisir Medan Belawan ... TikTok.mhtml
#
# Main comment DOM selectors observed:
#   data-e2e="comment-level-1"
#   data-e2e="comment-username-1"
#   data-e2e="comment-reply-1"
#
# Optional reply selectors supported when replies are loaded:
#   data-e2e="comment-level-2"
#   data-e2e="comment-username-2"
#   data-e2e="comment-reply-2"
#
# Required packages:
# install.packages(c(
#   "shiny", "DT", "xml2", "rvest", "stringr",
#   "openxlsx", "base64enc"
# ))
# ============================================================

# ============================================================
# SHINYLIVE-SAFE PACKAGE STRATEGY
# ============================================================

runtime_parser_packages <- c(
  "xml2",
  "rvest",
  "stringr",
  "base64enc"
)

check_runtime_packages <- function(
    packages = runtime_parser_packages
) {
  missing <- packages[
    !vapply(
      packages,
      requireNamespace,
      logical(1),
      quietly = TRUE
    )
  ]
  
  if (length(missing) > 0) {
    stop(
      "The following required WebAssembly R package(s) could not be loaded: ",
      paste(
        missing,
        collapse = ", "
      ),
      ". Re-export the Shinylive application with these packages available.",
      call. = FALSE
    )
  }
  
  invisible(TRUE)
}

# ============================================================
# UPLOAD CONFIGURATION
# ============================================================

MAX_UPLOAD_MB <- 500
options(
  shiny.maxRequestSize =
    MAX_UPLOAD_MB * 1024^2
)

# ============================================================
# CONSTANTS
# ============================================================

APP_NAME <- "STATCAL ONLINE"
APP_TITLE <- "STATCAL ONLINE TikTok Comment MHTML Extractor"
APP_UPDATED <- "Last updated on August 15, 2026 - XPath Parser v3 + Full Excel Export"
WEBSITE_URL <- "https://statcal.com/"
STATCAL_ONLINE_URL <- "https://statcal.com/statcal%20online.html"

# ============================================================
# GENERIC HELPERS
# ============================================================

safe_chr <- function(x) {
  if (
    is.null(x) ||
    length(x) == 0
  ) {
    return(NA_character_)
  }
  
  x <- as.character(
    x[1]
  )
  
  if (
    is.na(x) ||
    !nzchar(
      trimws(x)
    )
  ) {
    return(NA_character_)
  }
  
  stringr::str_squish(x)
}

first_valid_chr <- function(...) {
  vals <- list(...)
  
  for (v in vals) {
    v <- safe_chr(v)
    
    if (
      !is.na(v) &&
      nzchar(v)
    ) {
      return(v)
    }
  }
  
  NA_character_
}

safe_node_text <- function(
    node,
    css
) {
  tryCatch({
    el <- rvest::html_element(
      node,
      css
    )
    
    if (
      inherits(
        el,
        "xml_missing"
      )
    ) {
      return(
        NA_character_
      )
    }
    
    safe_chr(
      rvest::html_text2(el)
    )
  }, error = function(e) {
    NA_character_
  })
}

safe_node_attr <- function(
    node,
    css,
    attribute
) {
  tryCatch({
    el <- rvest::html_element(
      node,
      css
    )
    
    if (
      inherits(
        el,
        "xml_missing"
      )
    ) {
      return(
        NA_character_
      )
    }
    
    safe_chr(
      rvest::html_attr(
        el,
        attribute
      )
    )
  }, error = function(e) {
    NA_character_
  })
}

safe_xpath_nodes <- function(
    node,
    xpath
) {
  tryCatch(
    xml2::xml_find_all(
      node,
      xpath
    ),
    error = function(e) {
      list()
    }
  )
}

safe_xpath_node <- function(
    node,
    xpath
) {
  tryCatch({
    el <- xml2::xml_find_first(
      node,
      xpath
    )
    
    if (
      inherits(
        el,
        "xml_missing"
      )
    ) {
      return(NULL)
    }
    
    el
  }, error = function(e) {
    NULL
  })
}

safe_xpath_text <- function(
    node,
    xpath
) {
  el <- safe_xpath_node(
    node,
    xpath
  )
  
  if (is.null(el)) {
    return(
      NA_character_
    )
  }
  
  tryCatch(
    safe_chr(
      xml2::xml_text(el)
    ),
    error = function(e) {
      NA_character_
    }
  )
}

safe_xpath_attr <- function(
    node,
    xpath,
    attribute
) {
  el <- safe_xpath_node(
    node,
    xpath
  )
  
  if (is.null(el)) {
    return(
      NA_character_
    )
  }
  
  tryCatch(
    safe_chr(
      xml2::xml_attr(
        el,
        attribute
      )
    ),
    error = function(e) {
      NA_character_
    }
  )
}

make_display_safe <- function(df) {
  df <- as.data.frame(
    df,
    stringsAsFactors = FALSE
  )
  
  for (nm in names(df)) {
    if (
      is.factor(
        df[[nm]]
      )
    ) {
      df[[nm]] <- as.character(
        df[[nm]]
      )
    }
  }
  
  df
}

sanitize_filename <- function(
    x,
    fallback = "tiktok_comments"
) {
  x <- safe_chr(x)
  
  if (is.na(x)) {
    x <- fallback
  }
  
  x <- iconv(
    x,
    to = "ASCII//TRANSLIT",
    sub = ""
  )
  
  x <- gsub(
    "[^A-Za-z0-9_-]+",
    "_",
    x
  )
  
  x <- gsub(
    "_+",
    "_",
    x
  )
  
  x <- gsub(
    "^_|_$",
    "",
    x
  )
  
  if (!nzchar(x)) {
    x <- fallback
  }
  
  substr(
    x,
    1,
    90
  )
}

parse_compact_number <- function(x) {
  x <- safe_chr(x)
  
  if (is.na(x)) {
    return(
      NA_real_
    )
  }
  
  x <- toupper(x)
  
  x <- gsub(
    "[[:space:]]+",
    "",
    x
  )
  
  x <- gsub(
    ",",
    "",
    x,
    fixed = TRUE
  )
  
  if (!nzchar(x)) {
    return(
      NA_real_
    )
  }
  
  multiplier <- 1
  last_char <- substr(
    x,
    nchar(x),
    nchar(x)
  )
  
  if (last_char == "K") {
    multiplier <- 1e3
    x <- substr(
      x,
      1,
      nchar(x) - 1
    )
  } else if (
    last_char == "M"
  ) {
    multiplier <- 1e6
    x <- substr(
      x,
      1,
      nchar(x) - 1
    )
  } else if (
    last_char == "B"
  ) {
    multiplier <- 1e9
    x <- substr(
      x,
      1,
      nchar(x) - 1
    )
  }
  
  value <- suppressWarnings(
    as.numeric(x)
  )
  
  if (is.na(value)) {
    return(
      NA_real_
    )
  }
  
  value * multiplier
}

extract_regex_group <- function(
    text,
    pattern,
    group = 2
) {
  text <- safe_chr(text)
  
  if (is.na(text)) {
    return(
      NA_character_
    )
  }
  
  m <- stringr::str_match(
    text,
    stringr::regex(
      pattern,
      ignore_case = TRUE
    )
  )
  
  if (
    ncol(m) < group ||
    is.na(
      m[1, group]
    )
  ) {
    return(
      NA_character_
    )
  }
  
  safe_chr(
    m[1, group]
  )
}

# ============================================================
# MHTML / MIME HELPERS
# ============================================================

hex_byte_value <- function(
    two_chars
) {
  suppressWarnings(
    strtoi(
      two_chars,
      base = 16L
    )
  )
}

decode_quoted_printable <- function(x) {
  if (
    is.na(x) ||
    !nzchar(x)
  ) {
    return("")
  }
  
  x <- gsub(
    "=\\r\\n",
    "",
    x,
    perl = TRUE
  )
  
  x <- gsub(
    "=\\n",
    "",
    x,
    perl = TRUE
  )
  
  input_raw <- charToRaw(x)
  n <- length(input_raw)
  
  if (n == 0) {
    return("")
  }
  
  output_raw <- raw(n)
  i <- 1L
  j <- 1L
  
  while (i <= n) {
    if (
      input_raw[i] ==
      as.raw(61L) &&
      (i + 2L) <= n
    ) {
      pair <- rawToChar(
        input_raw[
          (i + 1L):
            (i + 2L)
        ]
      )
      
      if (
        grepl(
          "^[0-9A-Fa-f]{2}$",
          pair
        )
      ) {
        value <- hex_byte_value(
          pair
        )
        
        if (!is.na(value)) {
          output_raw[j] <-
            as.raw(value)
          
          i <- i + 3L
          j <- j + 1L
          next
        }
      }
    }
    
    output_raw[j] <-
      input_raw[i]
    
    i <- i + 1L
    j <- j + 1L
  }
  
  if (j == 1L) {
    return("")
  }
  
  decoded <- rawToChar(
    output_raw[
      seq_len(
        j - 1L
      )
    ]
  )
  
  Encoding(decoded) <- "UTF-8"
  
  iconv(
    decoded,
    from = "UTF-8",
    to = "UTF-8",
    sub = ""
  )
}

extract_mhtml_header_value <- function(
    lines,
    header_name
) {
  pattern <- paste0(
    "^",
    header_name,
    ":[[:space:]]*(.*)$"
  )
  
  idx <- grep(
    pattern,
    lines,
    ignore.case = TRUE,
    perl = TRUE
  )
  
  if (length(idx) == 0) {
    return(
      NA_character_
    )
  }
  
  value <- sub(
    pattern,
    "\\1",
    lines[idx[1]],
    ignore.case = TRUE,
    perl = TRUE
  )
  
  safe_chr(value)
}

extract_html_from_mhtml <- function(path) {
  if (!file.exists(path)) {
    stop(
      "Uploaded MHTML file could not be found."
    )
  }
  
  lines <- readLines(
    path,
    warn = FALSE,
    encoding = "latin1",
    skipNul = TRUE
  )
  
  if (length(lines) == 0) {
    stop(
      "The uploaded MHTML file is empty."
    )
  }
  
  global_blank <- which(
    trimws(lines) == ""
  )[1]
  
  if (is.na(global_blank)) {
    stop(
      "The MHTML header could not be identified."
    )
  }
  
  after_header <- lines[
    (global_blank + 1L):
      length(lines)
  ]
  
  first_nonempty <- which(
    nzchar(
      trimws(
        after_header
      )
    )
  )[1]
  
  if (is.na(first_nonempty)) {
    stop(
      "The MHTML MIME boundary could not be identified."
    )
  }
  
  boundary <- trimws(
    after_header[
      first_nonempty
    ]
  )
  
  html_ct_idx <- grep(
    "^Content-Type:[[:space:]]*text/html(?:[[:space:]]*;.*)?$",
    lines,
    ignore.case = TRUE,
    perl = TRUE
  )
  
  if (
    length(
      html_ct_idx
    ) == 0
  ) {
    html_ct_idx <- grep(
      "^Content-Type:.*text/html",
      lines,
      ignore.case = TRUE
    )
  }
  
  if (
    length(
      html_ct_idx
    ) == 0
  ) {
    stop(
      "No text/html MIME section was found in the MHTML file."
    )
  }
  
  part_start <-
    html_ct_idx[1]
  
  relative_blank <- which(
    trimws(
      lines[
        part_start:
          length(lines)
      ]
    ) == ""
  )[1]
  
  if (
    is.na(
      relative_blank
    )
  ) {
    stop(
      "The HTML MIME header is incomplete."
    )
  }
  
  body_start <-
    part_start +
    relative_blank
  
  search_lines <- if (
    (body_start + 1L) <=
    length(lines)
  ) {
    lines[
      (body_start + 1L):
        length(lines)
    ]
  } else {
    character(0)
  }
  
  boundary_candidates <- which(
    trimws(
      search_lines
    ) == boundary |
      trimws(
        search_lines
      ) == paste0(
        boundary,
        "--"
      )
  )
  
  if (
    length(
      boundary_candidates
    ) == 0
  ) {
    body_end <-
      length(lines)
  } else {
    body_end <-
      body_start +
      boundary_candidates[1] -
      1L
  }
  
  if (
    body_end <
    body_start
  ) {
    stop(
      "The HTML body in the MHTML file is empty."
    )
  }
  
  part_headers <- lines[
    part_start:
      (body_start - 1L)
  ]
  
  body_lines <- lines[
    body_start:
      body_end
  ]
  
  transfer_line <- part_headers[
    grep(
      "^Content-Transfer-Encoding:",
      part_headers,
      ignore.case = TRUE
    )
  ]
  
  transfer_encoding <- if (
    length(
      transfer_line
    ) > 0
  ) {
    tolower(
      trimws(
        sub(
          "^Content-Transfer-Encoding:[[:space:]]*",
          "",
          transfer_line[1],
          ignore.case = TRUE
        )
      )
    )
  } else {
    "8bit"
  }
  
  body_text <- paste(
    body_lines,
    collapse = "\r\n"
  )
  
  html <- if (
    grepl(
      "quoted-printable",
      transfer_encoding,
      fixed = TRUE
    )
  ) {
    decode_quoted_printable(
      body_text
    )
  } else if (
    grepl(
      "base64",
      transfer_encoding,
      fixed = TRUE
    )
  ) {
    raw_decoded <-
      base64enc::base64decode(
        gsub(
          "[[:space:]]+",
          "",
          body_text
        )
      )
    
    out <- rawToChar(
      raw_decoded
    )
    
    Encoding(out) <-
      "UTF-8"
    
    iconv(
      out,
      from = "UTF-8",
      to = "UTF-8",
      sub = ""
    )
  } else {
    iconv(
      body_text,
      from = "latin1",
      to = "UTF-8",
      sub = ""
    )
  }
  
  if (
    is.na(html) ||
    !nzchar(html)
  ) {
    stop(
      "The HTML section could not be decoded."
    )
  }
  
  list(
    html = html,
    snapshot_url =
      extract_mhtml_header_value(
        lines,
        "Snapshot-Content-Location"
      ),
    subject =
      extract_mhtml_header_value(
        lines,
        "Subject"
      ),
    saved_date =
      extract_mhtml_header_value(
        lines,
        "Date"
      ),
    transfer_encoding =
      transfer_encoding,
    boundary =
      boundary
  )
}

# ============================================================
# TIKTOK URL / VIDEO HELPERS
# ============================================================

extract_tiktok_username_from_url <- function(url) {
  extract_regex_group(
    url,
    "tiktok\\.com/@([^/?#]+)"
  )
}

extract_tiktok_video_id <- function(url) {
  extract_regex_group(
    url,
    "/video/([0-9]+)"
  )
}

extract_profile_username <- function(url) {
  extract_regex_group(
    url,
    "tiktok\\.com/@([^/?#]+)"
  )
}

detect_tiktok_layout <- function(doc) {
  level1 <- length(
    safe_xpath_nodes(
      doc,
      "//*[@data-e2e='comment-level-1']"
    )
  )
  
  level2 <- length(
    safe_xpath_nodes(
      doc,
      "//*[@data-e2e='comment-level-2']"
    )
  )
  
  username1 <- length(
    safe_xpath_nodes(
      doc,
      "//*[@data-e2e='comment-username-1']"
    )
  )
  
  reply1 <- length(
    safe_xpath_nodes(
      doc,
      "//*[@data-e2e='comment-reply-1']"
    )
  )
  
  layout_name <- if (
    level1 > 0 &&
    username1 > 0
  ) {
    "TikTok data-e2e comment layout - XPath"
  } else {
    "Unknown / unsupported TikTok layout"
  }
  
  list(
    name = layout_name,
    top_level_comments = level1,
    loaded_replies = level2,
    username_nodes = username1,
    reply_trigger_nodes = reply1
  )
}

first_data_e2e_text <- function(
    doc,
    key
) {
  safe_xpath_text(
    doc,
    paste0(
      "//*[@data-e2e='",
      key,
      "'][1]"
    )
  )
}

find_primary_feed_video <- function(
    doc,
    snapshot_url
) {
  feeds <- safe_xpath_nodes(
    doc,
    "//*[@data-e2e='feed-video']"
  )
  
  if (
    length(feeds) == 0
  ) {
    return(NULL)
  }
  
  username <-
    extract_tiktok_username_from_url(
      snapshot_url
    )
  
  if (!is.na(username)) {
    target_pattern <- paste0(
      "tiktok.com/@",
      tolower(username)
    )
    
    for (
      i in seq_along(feeds)
    ) {
      links <- safe_xpath_nodes(
        feeds[[i]],
        ".//a[@href]"
      )
      
      hrefs <- if (
        length(links) > 0
      ) {
        vapply(
          links,
          function(x) {
            value <- safe_chr(
              xml2::xml_attr(
                x,
                "href"
              )
            )
            
            ifelse(
              is.na(value),
              "",
              value
            )
          },
          character(1)
        )
      } else {
        character(0)
      }
      
      hrefs <- tolower(hrefs)
      
      if (
        any(
          grepl(
            target_pattern,
            hrefs,
            fixed = TRUE
          )
        )
      ) {
        return(
          feeds[[i]]
        )
      }
    }
  }
  
  feeds[[1]]
}

extract_feed_author <- function(
    feed,
    snapshot_url
) {
  url_username <-
    extract_tiktok_username_from_url(
      snapshot_url
    )
  
  links <- safe_xpath_nodes(
    feed,
    ".//a[@href]"
  )
  
  if (
    length(links) == 0
  ) {
    return(
      list(
        display_name = NA_character_,
        username = url_username,
        profile_url = ifelse(
          is.na(url_username),
          NA_character_,
          paste0(
            "https://www.tiktok.com/@",
            url_username
          )
        )
      )
    )
  }
  
  for (
    i in seq_along(links)
  ) {
    href <- safe_chr(
      rvest::html_attr(
        links[[i]],
        "href"
      )
    )
    
    username <-
      extract_profile_username(
        href
      )
    
    if (
      !is.na(username) &&
      (
        is.na(url_username) ||
        identical(
          tolower(username),
          tolower(url_username)
        )
      )
    ) {
      return(
        list(
          display_name =
            safe_chr(
              rvest::html_text2(
                links[[i]]
              )
            ),
          username =
            username,
          profile_url =
            href
        )
      )
    }
  }
  
  list(
    display_name =
      NA_character_,
    username =
      url_username,
    profile_url = ifelse(
      is.na(url_username),
      NA_character_,
      paste0(
        "https://www.tiktok.com/@",
        url_username
      )
    )
  )
}

extract_feed_relative_time <- function(feed) {
  spans <- tryCatch(
    rvest::html_elements(
      feed,
      "span"
    ),
    error = function(e) {
      list()
    }
  )
  
  if (
    length(spans) == 0
  ) {
    return(
      NA_character_
    )
  }
  
  texts <- tryCatch(
    rvest::html_text2(
      spans
    ),
    error = function(e) {
      character(0)
    }
  )
  
  texts <- stringr::str_squish(
    texts
  )
  
  texts <- sub(
    "^·[[:space:]]*",
    "",
    texts
  )
  
  patterns <- c(
    "^[0-9]+[smhdw][[:space:]]+ago$",
    "^[0-9]{4}-[0-9]{1,2}-[0-9]{1,2}$",
    "^[0-9]{1,2}-[0-9]{1,2}$",
    "^just now$"
  )
  
  for (pattern in patterns) {
    idx <- grep(
      pattern,
      texts,
      ignore.case = TRUE,
      perl = TRUE
    )
    
    if (
      length(idx) > 0
    ) {
      return(
        safe_chr(
          texts[
            idx[1]
          ]
        )
      )
    }
  }
  
  NA_character_
}

extract_feed_duration <- function(feed) {
  text <- tryCatch(
    safe_chr(
      rvest::html_text2(
        feed
      )
    ),
    error = function(e) {
      NA_character_
    }
  )
  
  if (is.na(text)) {
    return(
      NA_character_
    )
  }
  
  m <- stringr::str_match(
    text,
    "([0-9]{2}:[0-9]{2})[[:space:]]*/[[:space:]]*([0-9]{2}:[0-9]{2})"
  )
  
  if (
    ncol(m) >= 3 &&
    !is.na(
      m[1, 3]
    )
  ) {
    return(
      safe_chr(
        m[1, 3]
      )
    )
  }
  
  NA_character_
}

extract_video_metadata_base <- function(
    doc,
    mhtml_info
) {
  snapshot_url <-
    mhtml_info$snapshot_url
  
  canonical <- safe_xpath_attr(
    doc,
    "//link[@rel='canonical'][1]",
    "href"
  )
  
  video_url <- first_valid_chr(
    canonical,
    snapshot_url
  )
  
  feed <- find_primary_feed_video(
    doc,
    snapshot_url
  )
  
  author <- if (
    is.null(feed)
  ) {
    list(
      display_name =
        NA_character_,
      username =
        extract_tiktok_username_from_url(
          snapshot_url
        ),
      profile_url =
        NA_character_
    )
  } else {
    extract_feed_author(
      feed,
      snapshot_url
    )
  }
  
  caption <- if (
    is.null(feed)
  ) {
    NA_character_
  } else {
    safe_xpath_text(
      feed,
      ".//*[@data-e2e='video-desc'][1]"
    )
  }
  
  og_description <-
    safe_xpath_attr(
      doc,
      "//meta[@property='og:description'][1]",
      "content"
    )
  
  caption <- first_valid_chr(
    caption,
    og_description
  )
  
  relative_time <- if (
    is.null(feed)
  ) {
    NA_character_
  } else {
    extract_feed_relative_time(
      feed
    )
  }
  
  duration <- if (
    is.null(feed)
  ) {
    NA_character_
  } else {
    extract_feed_duration(
      feed
    )
  }
  
  verified_author <- if (
    is.null(feed)
  ) {
    FALSE
  } else {
    tryCatch(
      length(
        safe_xpath_nodes(
          feed,
          ".//*[contains(@aria-label,'Verified') or contains(@data-e2e,'verified')]"
        )
      ) > 0,
      error = function(e) {
        FALSE
      }
    )
  }
  
  like_display <-
    first_data_e2e_text(
      doc,
      "like-count"
    )
  
  comment_display <-
    first_data_e2e_text(
      doc,
      "comment-count"
    )
  
  favorite_display <-
    first_data_e2e_text(
      doc,
      "favorite-count"
    )
  
  share_display <-
    first_data_e2e_text(
      doc,
      "share-count"
    )
  
  list(
    video_url = video_url,
    video_id =
      extract_tiktok_video_id(
        video_url
      ),
    author_display_name =
      author$display_name,
    author_username =
      author$username,
    author_profile_url =
      author$profile_url,
    verified_author =
      verified_author,
    caption =
      caption,
    relative_time =
      relative_time,
    duration =
      duration,
    like_display =
      like_display,
    like_numeric =
      parse_compact_number(
        like_display
      ),
    comment_display =
      comment_display,
    comment_numeric =
      parse_compact_number(
        comment_display
      ),
    favorite_display =
      favorite_display,
    favorite_numeric =
      parse_compact_number(
        favorite_display
      ),
    share_display =
      share_display,
    share_numeric =
      parse_compact_number(
        share_display
      ),
    page_title =
      safe_xpath_text(
        doc,
        "//title[1]"
      ),
    og_title =
      safe_xpath_attr(
        doc,
        "//meta[@property='og:title'][1]",
        "content"
      ),
    og_description =
      og_description
  )
}

# ============================================================
# COMMENT HELPERS
# ============================================================

find_comment_content_container <- function(
    comment_node,
    level = 1L
) {
  username_key <- paste0(
    "comment-username-",
    level
  )
  
  reply_key <- paste0(
    "comment-reply-",
    level
  )
  
  xpath <- paste0(
    "ancestor::div[",
    ".//*[@data-e2e='",
    username_key,
    "'] and ",
    ".//*[@data-e2e='",
    reply_key,
    "']",
    "][1]"
  )
  
  safe_xpath_node(
    comment_node,
    xpath
  )
}

find_comment_item_context <- function(
    content_node
) {
  if (is.null(content_node)) {
    return(NULL)
  }
  
  current <-
    content_node
  
  for (
    i in seq_len(4)
  ) {
    current <- tryCatch(
      xml2::xml_parent(
        current
      ),
      error = function(e) {
        NULL
      }
    )
    
    if (is.null(current)) {
      break
    }
    
    has_img <- (
      length(
        safe_xpath_nodes(
          current,
          ".//img[@src]"
        )
      ) > 0
    )
    
    if (has_img) {
      return(
        current
      )
    }
  }
  
  content_node
}

extract_comment_time <- function(
    content_node
) {
  if (is.null(content_node)) {
    return(
      NA_character_
    )
  }
  
  spans <- tryCatch(
    rvest::html_elements(
      content_node,
      "span"
    ),
    error = function(e) {
      list()
    }
  )
  
  if (
    length(spans) == 0
  ) {
    return(
      NA_character_
    )
  }
  
  texts <- tryCatch(
    rvest::html_text2(
      spans
    ),
    error = function(e) {
      character(0)
    }
  )
  
  texts <- stringr::str_squish(
    texts
  )
  
  patterns <- c(
    "^[0-9]+[smhdw][[:space:]]+ago$",
    "^[0-9]{4}-[0-9]{1,2}-[0-9]{1,2}$",
    "^[0-9]{1,2}-[0-9]{1,2}$",
    "^just now$"
  )
  
  for (pattern in patterns) {
    idx <- grep(
      pattern,
      texts,
      ignore.case = TRUE,
      perl = TRUE
    )
    
    if (
      length(idx) > 0
    ) {
      return(
        safe_chr(
          texts[
            idx[1]
          ]
        )
      )
    }
  }
  
  NA_character_
}

extract_comment_like <- function(
    content_node
) {
  if (is.null(content_node)) {
    return(
      list(
        display =
          NA_character_,
        numeric =
          0
      )
    )
  }
  
  aria_nodes <- safe_xpath_nodes(
    content_node,
    ".//*[contains(translate(@aria-label,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'likes')]"
  )
  
  if (
    length(
      aria_nodes
    ) > 0
  ) {
    labels <- tryCatch(
      rvest::html_attr(
        aria_nodes,
        "aria-label"
      ),
      error = function(e) {
        character(0)
      }
    )
    
    for (label in labels) {
      label <- safe_chr(label)
      
      if (is.na(label)) {
        next
      }
      
      m <- stringr::str_match(
        label,
        stringr::regex(
          "([0-9]+(?:[.,][0-9]+)?[[:space:]]*[KMB]?)[[:space:]]+likes?",
          ignore_case = TRUE
        )
      )
      
      if (
        ncol(m) >= 2 &&
        !is.na(
          m[1, 2]
        )
      ) {
        display <- safe_chr(
          m[1, 2]
        )
        
        return(
          list(
            display =
              display,
            numeric =
              ifelse(
                is.na(
                  parse_compact_number(
                    display
                  )
                ),
                0,
                parse_compact_number(
                  display
                )
              )
          )
        )
      }
    }
  }
  
  list(
    display =
      NA_character_,
    numeric =
      0
  )
}

extract_reply_count_from_context <- function(
    node
) {
  if (is.null(node)) {
    return(0)
  }
  
  candidates <- list(node)
  current <- node
  
  for (
    i in seq_len(4)
  ) {
    current <- tryCatch(
      xml2::xml_parent(
        current
      ),
      error = function(e) {
        NULL
      }
    )
    
    if (is.null(current)) {
      break
    }
    
    candidates[[length(candidates) + 1L]] <- current
  }
  
  for (
    candidate in candidates
  ) {
    txt <- tryCatch(
      safe_chr(
        rvest::html_text2(
          candidate
        )
      ),
      error = function(e) {
        NA_character_
      }
    )
    
    if (is.na(txt)) {
      next
    }
    
    m <- stringr::str_match(
      txt,
      stringr::regex(
        "View[[:space:]]+([0-9,]+)[[:space:]]+repl(?:y|ies)",
        ignore_case = TRUE
      )
    )
    
    if (
      ncol(m) >= 2 &&
      !is.na(
        m[1, 2]
      )
    ) {
      value <- suppressWarnings(
        as.numeric(
          gsub(
            ",",
            "",
            m[1, 2],
            fixed = TRUE
          )
        )
      )
      
      if (!is.na(value)) {
        return(value)
      }
    }
  }
  
  0
}

extract_comment_profile <- function(
    content_node,
    level = 1L
) {
  if (is.null(content_node)) {
    return(
      list(
        display_name =
          NA_character_,
        username =
          NA_character_,
        profile_url =
          NA_character_
      )
    )
  }
  
  username_key <- paste0(
    "comment-username-",
    level
  )
  
  username_node <- safe_xpath_node(
    content_node,
    paste0(
      ".//*[@data-e2e='",
      username_key,
      "'][1]"
    )
  )
  
  if (is.null(username_node)) {
    return(
      list(
        display_name =
          NA_character_,
        username =
          NA_character_,
        profile_url =
          NA_character_
      )
    )
  }
  
  display_name <- tryCatch(
    safe_chr(
      xml2::xml_text(
        username_node
      )
    ),
    error = function(e) {
      NA_character_
    }
  )
  
  profile_url <- safe_xpath_attr(
    username_node,
    ".//a[@href][1]",
    "href"
  )
  
  username <-
    extract_profile_username(
      profile_url
    )
  
  list(
    display_name =
      display_name,
    username =
      username,
    profile_url =
      profile_url
  )
}

extract_comment_avatar <- function(
    content_node
) {
  context <-
    find_comment_item_context(
      content_node
    )
  
  if (is.null(context)) {
    return(
      NA_character_
    )
  }
  
  safe_xpath_attr(
    context,
    ".//img[@src][1]",
    "src"
  )
}

extract_comment_sticker <- function(
    content_node
) {
  if (is.null(content_node)) {
    return(
      NA_character_
    )
  }
  
  safe_xpath_attr(
    content_node,
    ".//*[@data-e2e='comment-sticker-comment']//img[@src][1]",
    "src"
  )
}

extract_comment_verified <- function(
    content_node
) {
  if (is.null(content_node)) {
    return(FALSE)
  }
  
  tryCatch(
    length(
      safe_xpath_nodes(
        content_node,
        ".//*[contains(@aria-label,'Verified') or contains(@data-e2e,'verified')]"
      )
    ) > 0,
    error = function(e) {
      FALSE
    }
  )
}

empty_comments_df <- function() {
  data.frame(
    Comment_No =
      integer(0),
    Local_Comment_Key =
      character(0),
    Comment_Level =
      character(0),
    Display_Name =
      character(0),
    Username =
      character(0),
    User_Profile_URL =
      character(0),
    Avatar_URL =
      character(0),
    Comment_Time_Display =
      character(0),
    Comment_Text =
      character(0),
    Comment_Type =
      character(0),
    Sticker_URL =
      character(0),
    Likes_Display =
      character(0),
    Likes_Numeric =
      numeric(0),
    Reply_Count =
      numeric(0),
    Verified_Account =
      character(0),
    Is_Video_Author =
      character(0),
    Source_Layout =
      character(0),
    stringsAsFactors =
      FALSE
  )
}

extract_tiktok_comment_level <- function(
    doc,
    level = 1L,
    video_author_username = NA_character_,
    start_no = 1L
) {
  comment_key <- paste0(
    "comment-level-",
    level
  )
  
  selector <- paste0(
    "[data-e2e='",
    comment_key,
    "']"
  )
  
  comment_nodes <- safe_xpath_nodes(
    doc,
    paste0(
      "//*[@data-e2e='",
      comment_key,
      "']"
    )
  )
  
  if (
    length(
      comment_nodes
    ) == 0
  ) {
    return(
      empty_comments_df()
    )
  }
  
  rows <- vector(
    "list",
    length(
      comment_nodes
    )
  )
  
  for (
    i in seq_along(
      comment_nodes
    )
  ) {
    comment_node <-
      comment_nodes[[i]]
    
    content_node <-
      find_comment_content_container(
        comment_node,
        level = level
      )
    
    if (is.null(content_node)) {
      content_node <- tryCatch(
        xml2::xml_parent(
          comment_node
        ),
        error = function(e) {
          NULL
        }
      )
    }
    
    profile <-
      extract_comment_profile(
        content_node,
        level = level
      )
    
    comment_text <- tryCatch(
      safe_chr(
        rvest::html_text2(
          comment_node
        )
      ),
      error = function(e) {
        NA_character_
      }
    )
    
    sticker_url <-
      extract_comment_sticker(
        content_node
      )
    
    comment_type <- if (
      !is.na(comment_text)
    ) {
      "Text"
    } else if (
      !is.na(sticker_url)
    ) {
      "Sticker"
    } else {
      "Empty / unavailable"
    }
    
    likes <-
      extract_comment_like(
        content_node
      )
    
    reply_count <- if (
      level == 1L
    ) {
      extract_reply_count_from_context(
        content_node
      )
    } else {
      0
    }
    
    verified <-
      extract_comment_verified(
        content_node
      )
    
    is_video_author <- (
      !is.na(
        video_author_username
      ) &&
        !is.na(
          profile$username
        ) &&
        identical(
          tolower(
            video_author_username
          ),
          tolower(
            profile$username
          )
        )
    )
    
    comment_no <-
      start_no +
      i -
      1L
    
    rows[[i]] <- data.frame(
      Comment_No =
        comment_no,
      Local_Comment_Key =
        sprintf(
          "TK-C-%06d",
          comment_no
        ),
      Comment_Level =
        ifelse(
          level == 1L,
          "Top-level",
          "Reply"
        ),
      Display_Name =
        profile$display_name,
      Username =
        profile$username,
      User_Profile_URL =
        profile$profile_url,
      Avatar_URL =
        extract_comment_avatar(
          content_node
        ),
      Comment_Time_Display =
        extract_comment_time(
          content_node
        ),
      Comment_Text =
        comment_text,
      Comment_Type =
        comment_type,
      Sticker_URL =
        sticker_url,
      Likes_Display =
        likes$display,
      Likes_Numeric =
        likes$numeric,
      Reply_Count =
        reply_count,
      Verified_Account =
        ifelse(
          verified,
          "Yes",
          "No"
        ),
      Is_Video_Author =
        ifelse(
          is_video_author,
          "Yes",
          "No"
        ),
      Source_Layout =
        "TikTok data-e2e comment layout - XPath",
      stringsAsFactors =
        FALSE
    )
  }
  
  out <- do.call(
    rbind,
    rows
  )
  
  rownames(out) <- NULL
  
  out
}

extract_tiktok_comments <- function(
    doc,
    video_author_username =
      NA_character_
) {
  top <- extract_tiktok_comment_level(
    doc,
    level = 1L,
    video_author_username =
      video_author_username,
    start_no = 1L
  )
  
  next_no <- nrow(top) + 1L
  
  replies <-
    extract_tiktok_comment_level(
      doc,
      level = 2L,
      video_author_username =
        video_author_username,
      start_no = next_no
    )
  
  if (
    nrow(top) == 0 &&
    nrow(replies) == 0
  ) {
    return(
      empty_comments_df()
    )
  }
  
  if (
    nrow(top) == 0
  ) {
    return(replies)
  }
  
  if (
    nrow(replies) == 0
  ) {
    return(top)
  }
  
  out <- rbind(
    top,
    replies
  )
  
  rownames(out) <- NULL
  
  out
}

# ============================================================
# VIDEO METADATA
# ============================================================

parse_video_metadata <- function(
    doc,
    mhtml_info,
    comments,
    video_base
) {
  layout <-
    detect_tiktok_layout(
      doc
    )
  
  total_extracted <-
    nrow(comments)
  
  top_level_detected <- if (
    total_extracted > 0
  ) {
    sum(
      comments$Comment_Level ==
        "Top-level",
      na.rm = TRUE
    )
  } else {
    0
  }
  
  replies_detected <- if (
    total_extracted > 0
  ) {
    sum(
      comments$Comment_Level ==
        "Reply",
      na.rm = TRUE
    )
  } else {
    0
  }
  
  reported_comments <-
    video_base$comment_numeric
  
  coverage <- if (
    !is.na(
      reported_comments
    ) &&
    reported_comments > 0
  ) {
    100 *
      total_extracted /
      reported_comments
  } else {
    NA_real_
  }
  
  data.frame(
    Item = c(
      "Video Author Display Name",
      "Video Author Username",
      "Video Author Profile URL",
      "Verified Video Author",
      "TikTok Video ID",
      "Video URL / Snapshot URL",
      "Video Caption",
      "Video Relative Time",
      "Video Duration",
      "Video Likes Display",
      "Video Likes Numeric",
      "TikTok Comment Count Display",
      "TikTok Comment Count Numeric",
      "Favorite Count Display",
      "Favorite Count Numeric",
      "Share Count Display",
      "Share Count Numeric",
      "Comments Detected in MHTML",
      "Top-Level Comments Detected",
      "Loaded Replies Detected",
      "Extraction Coverage (%)",
      "Detected Source Layout",
      "Parser Selector Mode",
      "XPath Top-Level Comment Nodes",
      "XPath Username Nodes",
      "XPath Reply Trigger Nodes",
      "HTML Page Title",
      "Open Graph Title",
      "Open Graph Description",
      "MHTML Subject",
      "MHTML Saved Date",
      "MHTML Transfer Encoding"
    ),
    Value = c(
      video_base$author_display_name,
      video_base$author_username,
      video_base$author_profile_url,
      ifelse(
        video_base$verified_author,
        "Yes",
        "No"
      ),
      video_base$video_id,
      video_base$video_url,
      video_base$caption,
      video_base$relative_time,
      video_base$duration,
      video_base$like_display,
      ifelse(
        is.na(
          video_base$like_numeric
        ),
        NA,
        as.character(
          video_base$like_numeric
        )
      ),
      video_base$comment_display,
      ifelse(
        is.na(
          video_base$comment_numeric
        ),
        NA,
        as.character(
          video_base$comment_numeric
        )
      ),
      video_base$favorite_display,
      ifelse(
        is.na(
          video_base$favorite_numeric
        ),
        NA,
        as.character(
          video_base$favorite_numeric
        )
      ),
      video_base$share_display,
      ifelse(
        is.na(
          video_base$share_numeric
        ),
        NA,
        as.character(
          video_base$share_numeric
        )
      ),
      total_extracted,
      top_level_detected,
      replies_detected,
      ifelse(
        is.na(coverage),
        NA,
        sprintf(
          "%.2f",
          coverage
        )
      ),
      layout$name,
      "xml2 XPath - avoids CSS/selectr for critical TikTok selectors",
      layout$top_level_comments,
      layout$username_nodes,
      layout$reply_trigger_nodes,
      video_base$page_title,
      video_base$og_title,
      video_base$og_description,
      mhtml_info$subject,
      mhtml_info$saved_date,
      mhtml_info$transfer_encoding
    ),
    stringsAsFactors =
      FALSE
  )
}

metadata_value <- function(
    metadata,
    item
) {
  if (
    is.null(metadata) ||
    nrow(metadata) == 0
  ) {
    return(
      NA_character_
    )
  }
  
  idx <- which(
    metadata$Item ==
      item
  )
  
  if (
    length(idx) == 0
  ) {
    return(
      NA_character_
    )
  }
  
  safe_chr(
    metadata$Value[
      idx[1]
    ]
  )
}

# ============================================================
# SUMMARY & DATA QUALITY
# ============================================================

make_engagement_summary <- function(
    comments
) {
  if (
    nrow(comments) == 0
  ) {
    return(
      data.frame(
        Metric =
          character(0),
        Value =
          character(0),
        stringsAsFactors =
          FALSE
      )
    )
  }
  
  likes <-
    comments$Likes_Numeric
  
  likes[
    is.na(likes)
  ] <- 0
  
  replies <-
    comments$Reply_Count
  
  replies[
    is.na(replies)
  ] <- 0
  
  data.frame(
    Metric = c(
      "Extracted comment rows",
      "Top-level comments",
      "Loaded reply comments",
      "Text comments",
      "Sticker-only comments",
      "Empty / unavailable comment bodies",
      "Comments with at least 1 visible like",
      "Total visible likes on extracted comments",
      "Top-level comments with visible replies",
      "Total visible reply count",
      "Verified commenting accounts",
      "Comments written by video author",
      "Mean likes per extracted comment",
      "Median likes per extracted comment",
      "Maximum likes on one extracted comment"
    ),
    Value = c(
      nrow(comments),
      sum(
        comments$Comment_Level ==
          "Top-level",
        na.rm = TRUE
      ),
      sum(
        comments$Comment_Level ==
          "Reply",
        na.rm = TRUE
      ),
      sum(
        comments$Comment_Type ==
          "Text",
        na.rm = TRUE
      ),
      sum(
        comments$Comment_Type ==
          "Sticker",
        na.rm = TRUE
      ),
      sum(
        comments$Comment_Type ==
          "Empty / unavailable",
        na.rm = TRUE
      ),
      sum(
        likes > 0,
        na.rm = TRUE
      ),
      sum(
        likes,
        na.rm = TRUE
      ),
      sum(
        replies > 0,
        na.rm = TRUE
      ),
      sum(
        replies,
        na.rm = TRUE
      ),
      sum(
        comments$Verified_Account ==
          "Yes",
        na.rm = TRUE
      ),
      sum(
        comments$Is_Video_Author ==
          "Yes",
        na.rm = TRUE
      ),
      sprintf(
        "%.2f",
        mean(
          likes,
          na.rm = TRUE
        )
      ),
      sprintf(
        "%.2f",
        stats::median(
          likes,
          na.rm = TRUE
        )
      ),
      max(
        likes,
        na.rm = TRUE
      )
    ),
    stringsAsFactors =
      FALSE
  )
}

make_quality_table <- function(
    comments,
    metadata
) {
  extracted <-
    nrow(comments)
  
  reported <- suppressWarnings(
    as.numeric(
      metadata_value(
        metadata,
        "TikTok Comment Count Numeric"
      )
    )
  )
  
  coverage <- if (
    !is.na(reported) &&
    reported > 0
  ) {
    100 *
      extracted /
      reported
  } else {
    NA_real_
  }
  
  missing_username <- if (
    extracted > 0
  ) {
    sum(
      is.na(
        comments$Username
      ) |
        !nzchar(
          trimws(
            comments$Username
          )
        )
    )
  } else {
    0
  }
  
  missing_display_name <- if (
    extracted > 0
  ) {
    sum(
      is.na(
        comments$Display_Name
      ) |
        !nzchar(
          trimws(
            comments$Display_Name
          )
        )
    )
  } else {
    0
  }
  
  missing_time <- if (
    extracted > 0
  ) {
    sum(
      is.na(
        comments$Comment_Time_Display
      ) |
        !nzchar(
          trimws(
            comments$Comment_Time_Display
          )
        )
    )
  } else {
    0
  }
  
  empty_body <- if (
    extracted > 0
  ) {
    sum(
      comments$Comment_Type ==
        "Empty / unavailable",
      na.rm = TRUE
    )
  } else {
    0
  }
  
  sticker_only <- if (
    extracted > 0
  ) {
    sum(
      comments$Comment_Type ==
        "Sticker",
      na.rm = TRUE
    )
  } else {
    0
  }
  
  potential_duplicate <- 0
  
  if (
    extracted > 1
  ) {
    key <- paste(
      ifelse(
        is.na(
          comments$Username
        ),
        "",
        comments$Username
      ),
      ifelse(
        is.na(
          comments$Comment_Text
        ),
        "",
        comments$Comment_Text
      ),
      ifelse(
        is.na(
          comments$Comment_Time_Display
        ),
        "",
        comments$Comment_Time_Display
      ),
      sep = "||"
    )
    
    potential_duplicate <-
      sum(
        duplicated(key)
      )
  }
  
  data.frame(
    Quality_Check = c(
      "TikTok reported comment count",
      "Comment rows detected in MHTML",
      "Estimated extraction coverage",
      "Missing username",
      "Missing display name",
      "Missing comment time display",
      "Sticker-only comments",
      "Empty / unavailable comment bodies",
      "Potential duplicate rows by username + text + time",
      "Native TikTok Comment ID available in supplied DOM",
      "Detected TikTok HTML layout"
    ),
    Value = c(
      ifelse(
        is.na(reported),
        NA,
        reported
      ),
      extracted,
      ifelse(
        is.na(coverage),
        NA,
        sprintf(
          "%.2f%%",
          coverage
        )
      ),
      missing_username,
      missing_display_name,
      missing_time,
      sticker_only,
      empty_body,
      potential_duplicate,
      "No",
      metadata_value(
        metadata,
        "Detected Source Layout"
      )
    ),
    Interpretation = c(
      "Comment count displayed by TikTok for the primary video when stored in the snapshot.",
      "Top-level comments plus any reply comments actually loaded and stored in the MHTML.",
      "Extracted rows divided by the TikTok comment count displayed for the video.",
      "Rows whose TikTok username could not be recovered from the stored profile URL.",
      "Rows whose visible account/display name could not be recovered.",
      "Rows without a recognizable relative date or date string in the stored comment block.",
      "Comments whose stored content is represented by a sticker image instead of text.",
      "Comment blocks with neither readable text nor a detected sticker image.",
      "Potential duplicates are flagged only; they are not automatically deleted because the supplied snapshots do not expose a native comment ID.",
      "The supplied MHTML examples did not expose a native TikTok comment identifier in the visible comment DOM; Local_Comment_Key is therefore generated only as a row key.",
      "The parser uses stable data-e2e attributes observed in the supplied TikTok snapshots rather than hashed CSS class names."
    ),
    stringsAsFactors =
      FALSE
  )
}

make_top_liked_comments <- function(
    comments,
    n = 15
) {
  if (
    nrow(comments) == 0
  ) {
    return(comments)
  }
  
  out <- comments
  
  out$Likes_Numeric[
    is.na(
      out$Likes_Numeric
    )
  ] <- 0
  
  out$Label <- ifelse(
    is.na(
      out$Display_Name
    ) |
      !nzchar(
        trimws(
          out$Display_Name
        )
      ),
    paste0(
      "Comment ",
      out$Comment_No
    ),
    out$Display_Name
  )
  
  ord <- order(
    -out$Likes_Numeric,
    out$Comment_No
  )
  
  out <- out[
    ord,
    ,
    drop = FALSE
  ]
  
  if (
    nrow(out) > n
  ) {
    out <- out[
      seq_len(n),
      ,
      drop = FALSE
    ]
  }
  
  rownames(out) <- NULL
  
  out
}

# ============================================================
# MAIN PARSER
# ============================================================

parse_tiktok_mhtml <- function(path) {
  check_runtime_packages()
  
  mhtml_info <-
    extract_html_from_mhtml(
      path
    )
  
  doc <- xml2::read_html(
    mhtml_info$html,
    encoding = "UTF-8"
  )
  
  layout <-
    detect_tiktok_layout(
      doc
    )
  
  if (
    identical(
      layout$name,
      "Unknown / unsupported TikTok layout"
    )
  ) {
    stop(
      "The uploaded MHTML does not contain the supported TikTok data-e2e comment layout. Make sure the TikTok comment panel was loaded before saving the page."
    )
  }
  
  video_base <-
    extract_video_metadata_base(
      doc,
      mhtml_info
    )
  
  comments <-
    extract_tiktok_comments(
      doc,
      video_author_username =
        video_base$author_username
    )
  
  metadata <-
    parse_video_metadata(
      doc,
      mhtml_info,
      comments,
      video_base
    )
  
  engagement <-
    make_engagement_summary(
      comments
    )
  
  quality <-
    make_quality_table(
      comments,
      metadata
    )
  
  list(
    comments =
      comments,
    metadata =
      metadata,
    engagement =
      engagement,
    quality =
      quality,
    layout =
      layout,
    mhtml_info =
      mhtml_info
  )
}

# ============================================================
# UI - PLAIN SHINY / SHINYLIVE SAFE
# ============================================================

metric_card <- function(
    output_id,
    label,
    icon_text = ""
) {
  shiny::div(
    class = "metric-card",
    shiny::div(
      class = "metric-label",
      paste0(
        icon_text,
        label
      )
    ),
    shiny::uiOutput(
      output_id
    )
  )
}

ui <- shiny::fluidPage(
  shiny::tags$head(
    shiny::tags$meta(
      name = "viewport",
      content = "width=device-width, initial-scale=1"
    ),
    
    shiny::tags$style(
      shiny::HTML("
        body {
          background: #f7f9fb;
          font-family: Arial, Helvetica, sans-serif;
          color: #242424;
        }

        .container-fluid {
          max-width: 1500px;
          padding: 22px 28px 70px 28px;
        }

        .app-hero {
          background: #ffffff;
          border: 1px solid #e4e7eb;
          border-top: 5px solid #FE2C55;
          border-radius: 12px;
          padding: 22px 24px;
          margin-bottom: 18px;
          box-shadow: 0 4px 14px rgba(0,0,0,0.05);
        }

        .app-title {
          font-size: 27px;
          font-weight: 800;
          color: #111111;
          margin-bottom: 5px;
        }

        .app-updated {
          font-size: 15px;
          font-weight: 700;
          color: #555555;
          margin-bottom: 13px;
        }

        .app-note {
          font-size: 14px;
          line-height: 1.65;
          margin-bottom: 8px;
        }

        .panel-card {
          background: #ffffff;
          border: 1px solid #e4e7eb;
          border-radius: 12px;
          padding: 18px;
          margin: 15px 0;
          box-shadow: 0 3px 12px rgba(0,0,0,0.045);
        }

        .panel-title {
          margin: 0 0 14px 0;
          font-size: 18px;
          font-weight: 800;
          color: #111111;
        }

        .metric-grid {
          display: grid;
          grid-template-columns: repeat(4, minmax(0, 1fr));
          gap: 14px;
          margin: 16px 0;
        }

        .metric-card {
          background: #ffffff;
          border: 1px solid #e4e7eb;
          border-radius: 12px;
          padding: 15px 17px;
          min-height: 105px;
          box-shadow: 0 3px 10px rgba(0,0,0,0.04);
        }

        .metric-label {
          color: #666666;
          font-size: 12px;
          font-weight: 700;
          text-transform: uppercase;
          margin-bottom: 9px;
        }

        .metric-value {
          font-size: 22px;
          line-height: 1.25;
          font-weight: 800;
          color: #252525;
          word-break: break-word;
        }

        .info-callout {
          background: #eafdfb;
          border-left: 5px solid #25F4EE;
          padding: 13px 14px;
          border-radius: 8px;
          margin: 10px 0;
          line-height: 1.55;
        }

        .warning-callout {
          background: #fff3f5;
          border-left: 5px solid #FE2C55;
          padding: 13px 14px;
          border-radius: 8px;
          margin: 10px 0;
          line-height: 1.55;
        }

        .success-callout {
          background: #eef8ef;
          border-left: 5px solid #2e7d32;
          padding: 13px 14px;
          border-radius: 8px;
          margin: 10px 0;
          line-height: 1.55;
        }

        .small-note {
          font-size: 12px;
          color: #666666;
          line-height: 1.5;
        }

        .nav-tabs {
          margin-top: 8px;
        }

        .nav-tabs > li > a {
          font-weight: 700;
        }

        table.dataTable tbody td {
          vertical-align: top;
        }

        @media (max-width: 900px) {
          .metric-grid {
            grid-template-columns: repeat(2, minmax(0, 1fr));
          }
        }

        @media (max-width: 560px) {
          .container-fluid {
            padding: 14px 12px 50px 12px;
          }

          .metric-grid {
            grid-template-columns: 1fr;
          }

          .app-title {
            font-size: 23px;
          }
        }
      ")
    )
  ),
  
  shiny::div(
    class = "app-hero",
    
    shiny::div(
      class = "app-title",
      APP_TITLE
    ),
    
    shiny::div(
      class = "app-updated",
      paste0(
        APP_UPDATED,
        " - Shinylive Safe UI"
      )
    ),
    
    shiny::p(
      class = "app-note",
      "This application extracts TikTok comments from a locally saved MHTML snapshot. ",
      "No TikTok API key is required. Only video information and comments already loaded and stored in the uploaded .mhtml/.mht file are processed."
    ),
    
    shiny::p(
      class = "app-note",
      
      shiny::strong(
        "Website: "
      ),
      
      shiny::tags$a(
        href =
          WEBSITE_URL,
        target =
          "_blank",
        WEBSITE_URL
      ),
      
      shiny::tags$br(),
      
      shiny::strong(
        "STATCAL ONLINE: "
      ),
      
      shiny::tags$a(
        href =
          STATCAL_ONLINE_URL,
        target =
          "_blank",
        STATCAL_ONLINE_URL
      )
    )
  ),
  
  shiny::tabsetPanel(
    id = "main_tabs",
    
    # --------------------------------------------------------
    # TAB 1
    # --------------------------------------------------------
    shiny::tabPanel(
      "1. Upload MHTML",
      
      shiny::fluidRow(
        shiny::column(
          width = 4,
          
          shiny::div(
            class = "panel-card",
            
            shiny::h3(
              class =
                "panel-title",
              "Upload TikTok MHTML"
            ),
            
            shiny::fileInput(
              "mhtml_file",
              "Choose .mhtml or .mht file",
              accept = c(
                ".mhtml",
                ".mht",
                "multipart/related"
              )
            ),
            
            shiny::p(
              class = "small-note",
              paste0(
                "Maximum upload size: ",
                MAX_UPLOAD_MB,
                " MB. "
              ),
              "Open the TikTok video, display the comment panel, scroll until the desired comments are loaded, and then save the page as MHTML."
            )
          )
        ),
        
        shiny::column(
          width = 8,
          
          shiny::div(
            class = "panel-card",
            
            shiny::h3(
              class =
                "panel-title",
              "Important"
            ),
            
            shiny::div(
              class =
                "warning-callout",
              shiny::strong(
                "MHTML is a browser snapshot. "
              ),
              "The extractor can recover only comments that were actually loaded into the TikTok page before the snapshot was saved."
            ),
            
            shiny::div(
              class =
                "success-callout",
              shiny::strong(
                "No API. "
              ),
              "The application processes the uploaded local snapshot and does not call the TikTok API."
            ),
            
            shiny::div(
              class =
                "info-callout",
              shiny::strong(
                "Stable selector strategy. "
              ),
              "The parser uses TikTok data-e2e attributes observed in the supplied MHTML examples. In this version, critical comment selectors are executed with xml2 XPath so they do not depend on selectr CSS-selector compatibility in Shinylive."
            )
          )
        )
      ),
      
      shiny::div(
        class = "metric-grid",
        
        metric_card(
          "metric_author",
          "Video Author",
          "👤 "
        ),
        
        metric_card(
          "metric_video_likes",
          "Video Likes",
          "♥ "
        ),
        
        metric_card(
          "metric_tiktok_comments",
          "TikTok Comments",
          "💬 "
        ),
        
        metric_card(
          "metric_extracted_comments",
          "Extracted Comments",
          "↓ "
        )
      ),
      
      shiny::div(
        class = "panel-card",
        
        shiny::h3(
          class = "panel-title",
          "TikTok Video Metadata"
        ),
        
        DT::DTOutput(
          "metadata_table"
        )
      )
    ),
    
    # --------------------------------------------------------
    # TAB 2
    # --------------------------------------------------------
    shiny::tabPanel(
      "2. Comment Dataset",
      
      shiny::div(
        class = "panel-card",
        
        shiny::h3(
          class =
            "panel-title",
          "Extracted TikTok Comments"
        ),
        
        shiny::p(
          class = "small-note",
          "Use the Search box to find usernames or comment text. ",
          "The Excel - All Data button exports the COMPLETE extracted TikTok comment dataset, not only the currently displayed page."
        ),
        
        shiny::downloadButton(
          "download_comments_excel_all",
          "Download All Comments Excel",
          class = "btn-success"
        ),
        
        shiny::span(
          class = "small-note",
          style =
            "margin-left: 10px;",
          "Exports ALL extracted rows."
        ),
        
        shiny::br(),
        shiny::br(),
        
        shiny::div(
          class =
            "info-callout",
          shiny::strong(
            "Full-data export: "
          ),
          "Use Excel - All Data above the table to export every extracted comment row directly from the browser. ",
          "This is independent of the 25-row page currently shown."
        ),
        
        DT::DTOutput(
          "comments_table"
        )
      )
    ),
    
    # --------------------------------------------------------
    # TAB 3
    # --------------------------------------------------------
    shiny::tabPanel(
      "3. Summary & Data Quality",
      
      shiny::fluidRow(
        shiny::column(
          width = 7,
          
          shiny::div(
            class = "panel-card",
            
            shiny::h3(
              class =
                "panel-title",
              "Top Liked Extracted Comments"
            ),
            
            shiny::plotOutput(
              "top_likes_plot",
              height = "520px"
            )
          )
        ),
        
        shiny::column(
          width = 5,
          
          shiny::div(
            class = "panel-card",
            
            shiny::h3(
              class =
                "panel-title",
              "Comment Engagement Summary"
            ),
            
            DT::DTOutput(
              "engagement_table"
            )
          )
        )
      ),
      
      shiny::div(
        class = "panel-card",
        
        shiny::h3(
          class =
            "panel-title",
          "Extraction Quality Checks"
        ),
        
        DT::DTOutput(
          "quality_table"
        )
      )
    ),
    
    # --------------------------------------------------------
    # TAB 4
    # --------------------------------------------------------
    shiny::tabPanel(
      "4. Export",
      
      shiny::fluidRow(
        shiny::column(
          width = 6,
          
          shiny::div(
            class = "panel-card",
            
            shiny::h3(
              class =
                "panel-title",
              "Export Complete Excel Workbook"
            ),
            
            shiny::p(
              "Contains Comments, Video Metadata, Engagement Summary, Data Quality, and Extraction Info."
            ),
            
            shiny::downloadButton(
              "download_excel",
              "Download Complete Excel (.xlsx)"
            )
          )
        ),
        
        shiny::column(
          width = 6,
          
          shiny::div(
            class = "panel-card",
            
            shiny::h3(
              class =
                "panel-title",
              "Export Comment Dataset"
            ),
            
            shiny::p(
              "Download all extracted TikTok comments as CSV."
            ),
            
            shiny::downloadButton(
              "download_csv",
              "Download All Comments CSV"
            )
          )
        )
      )
    ),
    
    # --------------------------------------------------------
    # TAB 5
    # --------------------------------------------------------
    shiny::tabPanel(
      "5. How to Prepare MHTML",
      
      shiny::div(
        class = "panel-card",
        
        shiny::h3(
          class =
            "panel-title",
          "Recommended Workflow"
        ),
        
        shiny::tags$ol(
          shiny::tags$li(
            "Open the desired TikTok video directly in Chrome or another browser that can save MHTML."
          ),
          
          shiny::tags$li(
            "Display the TikTok comment panel."
          ),
          
          shiny::tags$li(
            "Scroll repeatedly through the comment panel until the desired number of comments is loaded."
          ),
          
          shiny::tags$li(
            "If more comments can still be loaded, continue scrolling before saving the snapshot."
          ),
          
          shiny::tags$li(
            "If reply text is important, click View replies for the desired threads before saving. The current supplied examples store visible reply counts but do not contain loaded level-2 reply text."
          ),
          
          shiny::tags$li(
            "Wait briefly after scrolling so the comment content and profile information finish loading."
          ),
          
          shiny::tags$li(
            "Save the page using the browser's MHTML / Webpage, Single File option."
          ),
          
          shiny::tags$li(
            "Upload the saved .mhtml/.mht file into this STATCAL ONLINE application."
          ),
          
          shiny::tags$li(
            "Review the detected comment count, extraction coverage, and Data Quality tab before using the dataset for research."
          ),
          
          shiny::tags$li(
            "Download the complete result in Excel or CSV format."
          )
        ),
        
        shiny::div(
          class =
            "warning-callout",
          shiny::strong(
            "Important limitation: "
          ),
          "TikTok can change its HTML structure. The supplied examples expose comments through data-e2e attributes, which are used by this parser. Future interface changes may require selector updates."
        ),
        
        shiny::div(
          class =
            "info-callout",
          shiny::strong(
            "Comment ID note: "
          ),
          "The supplied snapshots do not expose a native TikTok Comment ID in the visible comment DOM. The application therefore creates Local_Comment_Key only as an internal row identifier and does not present it as an official TikTok ID."
        )
      )
    )
  )
)

# ============================================================
# SERVER
# ============================================================

server <- function(
    input,
    output,
    session
) {
  parsed_data <- shiny::reactive({
    shiny::req(
      input$mhtml_file
    )
    
    uploaded_mb <-
      input$mhtml_file$size /
      1024^2
    
    shiny::validate(
      shiny::need(
        is.na(
          uploaded_mb
        ) ||
          uploaded_mb <=
          MAX_UPLOAD_MB,
        paste0(
          "The uploaded MHTML file is ",
          round(
            uploaded_mb,
            2
          ),
          " MB, which exceeds the configured application limit of ",
          MAX_UPLOAD_MB,
          " MB."
        )
      )
    )
    
    ext <- tolower(
      tools::file_ext(
        input$mhtml_file$name
      )
    )
    
    shiny::validate(
      shiny::need(
        ext %in% c(
          "mhtml",
          "mht"
        ),
        "Please upload a .mhtml or .mht file."
      )
    )
    
    shiny::withProgress(
      message =
        "Reading TikTok MHTML snapshot...",
      value =
        0.1,
      {
        result <- tryCatch(
          {
            shiny::incProgress(
              0.2,
              detail =
                "Decoding HTML from MHTML"
            )
            
            parsed <-
              parse_tiktok_mhtml(
                input$mhtml_file$datapath
              )
            
            shiny::incProgress(
              0.55,
              detail =
                "Extracting TikTok comments"
            )
            
            parsed
          },
          error = function(e) {
            shiny::validate(
              shiny::need(
                FALSE,
                paste(
                  "Unable to parse the uploaded TikTok MHTML file:",
                  conditionMessage(e)
                )
              )
            )
          }
        )
        
        shiny::incProgress(
          0.15,
          detail =
            "Preparing tables"
        )
        
        result
      }
    )
  })
  
  comments_data <- shiny::reactive({
    parsed_data()$comments
  })
  
  metadata_data <- shiny::reactive({
    parsed_data()$metadata
  })
  
  engagement_data <- shiny::reactive({
    parsed_data()$engagement
  })
  
  quality_data <- shiny::reactive({
    parsed_data()$quality
  })
  
  metric_ui <- function(value) {
    shiny::div(
      class =
        "metric-value",
      value
    )
  }
  
  # ----------------------------------------------------------
  # VALUE CARDS
  # ----------------------------------------------------------
  
  output$metric_author <- shiny::renderUI({
    if (
      is.null(
        input$mhtml_file
      )
    ) {
      return(
        metric_ui("-")
      )
    }
    
    author <- first_valid_chr(
      metadata_value(
        metadata_data(),
        "Video Author Display Name"
      ),
      metadata_value(
        metadata_data(),
        "Video Author Username"
      )
    )
    
    metric_ui(
      ifelse(
        is.na(author),
        "N/A",
        author
      )
    )
  })
  
  output$metric_video_likes <- shiny::renderUI({
    if (
      is.null(
        input$mhtml_file
      )
    ) {
      return(
        metric_ui("-")
      )
    }
    
    likes <- metadata_value(
      metadata_data(),
      "Video Likes Display"
    )
    
    metric_ui(
      ifelse(
        is.na(likes),
        "N/A",
        likes
      )
    )
  })
  
  output$metric_tiktok_comments <- shiny::renderUI({
    if (
      is.null(
        input$mhtml_file
      )
    ) {
      return(
        metric_ui("-")
      )
    }
    
    total <- metadata_value(
      metadata_data(),
      "TikTok Comment Count Display"
    )
    
    metric_ui(
      ifelse(
        is.na(total),
        "N/A",
        total
      )
    )
  })
  
  output$metric_extracted_comments <- shiny::renderUI({
    if (
      is.null(
        input$mhtml_file
      )
    ) {
      return(
        metric_ui("-")
      )
    }
    
    metric_ui(
      nrow(
        comments_data()
      )
    )
  })
  
  # ----------------------------------------------------------
  # TABLES
  # ----------------------------------------------------------
  
  output$metadata_table <- DT::renderDT({
    shiny::req(
      input$mhtml_file
    )
    
    DT::datatable(
      make_display_safe(
        metadata_data()
      ),
      rownames = FALSE,
      options = list(
        dom = "t",
        scrollX = TRUE,
        pageLength = 30
      )
    )
  })
  
  output$comments_table <- DT::renderDT({
    shiny::req(
      input$mhtml_file
    )
    
    comments <- make_display_safe(
      comments_data()
    )
    
    shiny::validate(
      shiny::need(
        nrow(comments) > 0,
        "No supported TikTok comment blocks were detected in this MHTML snapshot."
      )
    )
    
    DT::datatable(
      comments,
      rownames = FALSE,
      filter = "top",
      extensions = c(
        "Buttons"
      ),
      options = list(
        scrollX = TRUE,
        scrollY = "620px",
        pageLength = 25,
        lengthMenu = c(
          10,
          25,
          50,
          100
        ),
        autoWidth = TRUE,
        deferRender = TRUE,
        
        buttons = list(
          list(
            extend = "copy",
            text = "Copy - All Data",
            exportOptions = list(
              modifier = list(
                page = "all",
                search = "none",
                order = "applied"
              )
            )
          ),
          
          list(
            extend = "csv",
            text = "CSV - All Data",
            filename =
              "STATCAL_TikTok_Comments_All_Data",
            exportOptions = list(
              modifier = list(
                page = "all",
                search = "none",
                order = "applied"
              )
            )
          ),
          
          list(
            extend = "excel",
            text = "Excel - All Data",
            filename =
              "STATCAL_TikTok_Comments_All_Data",
            title =
              "STATCAL TikTok Comments - All Extracted Data",
            exportOptions = list(
              modifier = list(
                page = "all",
                search = "none",
                order = "applied"
              )
            )
          )
        ),
        
        dom = "Bfrtip"
      )
    )
  }, server = FALSE)
  
  output$engagement_table <- DT::renderDT({
    shiny::req(
      input$mhtml_file
    )
    
    DT::datatable(
      make_display_safe(
        engagement_data()
      ),
      rownames = FALSE,
      options = list(
        dom = "t",
        scrollX = TRUE,
        pageLength = 20
      )
    )
  })
  
  output$quality_table <- DT::renderDT({
    shiny::req(
      input$mhtml_file
    )
    
    DT::datatable(
      make_display_safe(
        quality_data()
      ),
      rownames = FALSE,
      options = list(
        dom = "t",
        scrollX = TRUE,
        pageLength = 20
      )
    )
  })
  
  # ----------------------------------------------------------
  # PLOT
  # ----------------------------------------------------------
  
  output$top_likes_plot <- shiny::renderPlot({
    shiny::req(
      input$mhtml_file
    )
    
    comments <-
      comments_data()
    
    shiny::validate(
      shiny::need(
        nrow(comments) > 0,
        "Comment data are not available."
      )
    )
    
    likes <-
      comments$Likes_Numeric
    
    likes[
      is.na(likes)
    ] <- 0
    
    shiny::validate(
      shiny::need(
        any(
          likes > 0
        ),
        "Visible per-comment like counts are not stored in this MHTML snapshot."
      )
    )
    
    plot_df <-
      make_top_liked_comments(
        comments,
        n = 15
      )
    
    values <-
      plot_df$Likes_Numeric
    
    labels <-
      plot_df$Label
    
    old_par <- graphics::par(
      mar = c(
        5,
        11,
        4,
        2
      )
    )
    
    on.exit(
      graphics::par(
        old_par
      ),
      add = TRUE
    )
    
    mids <- graphics::barplot(
      rev(values),
      names.arg =
        rev(labels),
      horiz = TRUE,
      las = 1,
      border = NA,
      main =
        "Top 15 Liked TikTok Comments",
      xlab =
        "Visible Like Count"
    )
    
    graphics::text(
      x =
        rev(values),
      y =
        mids,
      labels =
        format(
          rev(values),
          big.mark = ",",
          scientific = FALSE,
          trim = TRUE
        ),
      pos = 4,
      cex = 0.8
    )
  })
  
  # ----------------------------------------------------------
  # FULL COMMENTS EXCEL
  # ----------------------------------------------------------
  
  output$download_comments_excel_all <-
    shiny::downloadHandler(
      filename = function() {
        shiny::req(
          input$mhtml_file
        )
        
        username <- metadata_value(
          metadata_data(),
          "Video Author Username"
        )
        
        video_id <- metadata_value(
          metadata_data(),
          "TikTok Video ID"
        )
        
        base <- paste(
          first_valid_chr(
            username,
            "tiktok"
          ),
          first_valid_chr(
            video_id,
            "video"
          ),
          sep = "_"
        )
        
        paste0(
          sanitize_filename(
            base
          ),
          "_All_Extracted_TikTok_Comments.xlsx"
        )
      },
      
      content = function(file) {
        if (
          !requireNamespace(
            "openxlsx",
            quietly = TRUE
          )
        ) {
          stop(
            "The openxlsx package is not available.",
            call. = FALSE
          )
        }
        
        comments <-
          make_display_safe(
            comments_data()
          )
        
        shiny::validate(
          shiny::need(
            nrow(comments) > 0,
            "No extracted TikTok comments are available for export."
          )
        )
        
        wb <-
          openxlsx::createWorkbook()
        
        openxlsx::addWorksheet(
          wb,
          "Comments"
        )
        
        openxlsx::writeData(
          wb,
          "Comments",
          comments,
          keepNA = FALSE,
          withFilter = TRUE
        )
        
        header_style <-
          openxlsx::createStyle(
            textDecoration = "bold",
            fgFill = "#DDFCF9",
            border = "Bottom",
            halign = "center",
            valign = "center"
          )
        
        wrap_style <-
          openxlsx::createStyle(
            wrapText = TRUE,
            valign = "top"
          )
        
        openxlsx::addStyle(
          wb,
          "Comments",
          header_style,
          rows = 1,
          cols = seq_len(
            ncol(comments)
          ),
          gridExpand = TRUE
        )
        
        openxlsx::freezePane(
          wb,
          "Comments",
          firstRow = TRUE
        )
        
        openxlsx::setColWidths(
          wb,
          "Comments",
          cols = seq_len(
            ncol(comments)
          ),
          widths = "auto"
        )
        
        long_columns <- c(
          "Comment_Text",
          "User_Profile_URL",
          "Avatar_URL",
          "Sticker_URL"
        )
        
        wrap_idx <- which(
          names(comments) %in%
            long_columns
        )
        
        if (
          length(
            wrap_idx
          ) > 0 &&
          nrow(comments) > 0
        ) {
          openxlsx::addStyle(
            wb,
            "Comments",
            wrap_style,
            rows =
              2:
              (nrow(comments) + 1),
            cols =
              wrap_idx,
            gridExpand = TRUE,
            stack = TRUE
          )
          
          openxlsx::setColWidths(
            wb,
            "Comments",
            cols =
              wrap_idx,
            widths = 45
          )
        }
        
        openxlsx::addWorksheet(
          wb,
          "Export Info"
        )
        
        export_info <-
          data.frame(
            Item = c(
              "Application",
              "Video Author Username",
              "TikTok Video ID",
              "Uploaded MHTML",
              "Detected Layout",
              "Total Rows Exported",
              "Export Scope",
              "API Used",
              "Export Timestamp"
            ),
            Value = c(
              APP_TITLE,
              metadata_value(
                metadata_data(),
                "Video Author Username"
              ),
              metadata_value(
                metadata_data(),
                "TikTok Video ID"
              ),
              input$mhtml_file$name,
              metadata_value(
                metadata_data(),
                "Detected Source Layout"
              ),
              nrow(comments),
              "ALL extracted TikTok comment rows; independent of DT pagination, page length, and Search filter",
              "No",
              format(
                Sys.time(),
                "%Y-%m-%d %H:%M:%S"
              )
            ),
            stringsAsFactors =
              FALSE
          )
        
        openxlsx::writeData(
          wb,
          "Export Info",
          export_info
        )
        
        openxlsx::addStyle(
          wb,
          "Export Info",
          header_style,
          rows = 1,
          cols = seq_len(
            ncol(
              export_info
            )
          ),
          gridExpand = TRUE
        )
        
        openxlsx::setColWidths(
          wb,
          "Export Info",
          cols = seq_len(
            ncol(
              export_info
            )
          ),
          widths = "auto"
        )
        
        openxlsx::saveWorkbook(
          wb,
          file,
          overwrite = TRUE
        )
      }
    )
  
  # ----------------------------------------------------------
  # CSV
  # ----------------------------------------------------------
  
  output$download_csv <-
    shiny::downloadHandler(
      filename = function() {
        shiny::req(
          input$mhtml_file
        )
        
        username <- metadata_value(
          metadata_data(),
          "Video Author Username"
        )
        
        video_id <- metadata_value(
          metadata_data(),
          "TikTok Video ID"
        )
        
        base <- paste(
          first_valid_chr(
            username,
            "tiktok"
          ),
          first_valid_chr(
            video_id,
            "video"
          ),
          sep = "_"
        )
        
        paste0(
          sanitize_filename(
            base
          ),
          "_TikTok_Comments.csv"
        )
      },
      
      content = function(file) {
        utils::write.csv(
          comments_data(),
          file,
          row.names = FALSE,
          fileEncoding = "UTF-8"
        )
      }
    )
  
  # ----------------------------------------------------------
  # COMPLETE EXCEL WORKBOOK
  # ----------------------------------------------------------
  
  output$download_excel <-
    shiny::downloadHandler(
      filename = function() {
        shiny::req(
          input$mhtml_file
        )
        
        username <- metadata_value(
          metadata_data(),
          "Video Author Username"
        )
        
        video_id <- metadata_value(
          metadata_data(),
          "TikTok Video ID"
        )
        
        base <- paste(
          first_valid_chr(
            username,
            "tiktok"
          ),
          first_valid_chr(
            video_id,
            "video"
          ),
          sep = "_"
        )
        
        paste0(
          sanitize_filename(
            base
          ),
          "_TikTok_MHTML_Extraction.xlsx"
        )
      },
      
      content = function(file) {
        if (
          !requireNamespace(
            "openxlsx",
            quietly = TRUE
          )
        ) {
          stop(
            "The openxlsx package is not available.",
            call. = FALSE
          )
        }
        
        wb <-
          openxlsx::createWorkbook()
        
        header_style <-
          openxlsx::createStyle(
            textDecoration = "bold",
            fgFill = "#DDFCF9",
            border = "Bottom",
            halign = "center",
            valign = "center"
          )
        
        wrap_style <-
          openxlsx::createStyle(
            wrapText = TRUE,
            valign = "top"
          )
        
        add_sheet <- function(
    sheet_name,
    df,
    wrap_columns = NULL
        ) {
          openxlsx::addWorksheet(
            wb,
            sheet_name
          )
          
          df <- make_display_safe(
            as.data.frame(
              df,
              stringsAsFactors = FALSE
            )
          )
          
          openxlsx::writeData(
            wb,
            sheet_name,
            df,
            keepNA = FALSE
          )
          
          if (
            ncol(df) > 0
          ) {
            openxlsx::addStyle(
              wb,
              sheet_name,
              header_style,
              rows = 1,
              cols = seq_len(
                ncol(df)
              ),
              gridExpand = TRUE
            )
            
            openxlsx::freezePane(
              wb,
              sheet_name,
              firstRow = TRUE
            )
            
            openxlsx::setColWidths(
              wb,
              sheet_name,
              cols = seq_len(
                ncol(df)
              ),
              widths = "auto"
            )
            
            if (
              !is.null(
                wrap_columns
              )
            ) {
              wrap_idx <- which(
                names(df) %in%
                  wrap_columns
              )
              
              if (
                length(
                  wrap_idx
                ) > 0 &&
                nrow(df) > 0
              ) {
                openxlsx::addStyle(
                  wb,
                  sheet_name,
                  wrap_style,
                  rows =
                    2:
                    (nrow(df) + 1),
                  cols =
                    wrap_idx,
                  gridExpand = TRUE,
                  stack = TRUE
                )
                
                openxlsx::setColWidths(
                  wb,
                  sheet_name,
                  cols =
                    wrap_idx,
                  widths = 45
                )
              }
            }
          }
        }
        
        add_sheet(
          "Comments",
          comments_data(),
          wrap_columns = c(
            "Comment_Text",
            "User_Profile_URL",
            "Avatar_URL",
            "Sticker_URL"
          )
        )
        
        add_sheet(
          "Video Metadata",
          metadata_data(),
          wrap_columns = c(
            "Value"
          )
        )
        
        add_sheet(
          "Engagement Summary",
          engagement_data()
        )
        
        add_sheet(
          "Data Quality",
          quality_data(),
          wrap_columns = c(
            "Interpretation"
          )
        )
        
        extraction_info <-
          data.frame(
            Item = c(
              "Application",
              "Processing Timestamp",
              "Uploaded Filename",
              "Extraction Method",
              "Detected TikTok Layout",
              "Top-Level Selector",
              "Reply Selector",
              "API Used",
              "Important Limitation"
            ),
            Value = c(
              APP_TITLE,
              format(
                Sys.time(),
                "%Y-%m-%d %H:%M:%S"
              ),
              input$mhtml_file$name,
              "Local TikTok MHTML parsing using xml2/rvest with data-e2e selectors",
              metadata_value(
                metadata_data(),
                "Detected Source Layout"
              ),
              "data-e2e='comment-level-1'",
              "data-e2e='comment-level-2' when replies are loaded in the snapshot",
              "No",
              "Only comments, replies, stickers, engagement information, and video metadata actually loaded and stored in the uploaded MHTML snapshot can be extracted."
            ),
            stringsAsFactors =
              FALSE
          )
        
        add_sheet(
          "Extraction Info",
          extraction_info,
          wrap_columns = c(
            "Value"
          )
        )
        
        openxlsx::saveWorkbook(
          wb,
          file,
          overwrite = TRUE
        )
      }
    )
}

# ============================================================
# RUN APP
# ============================================================

# Set STATCAL_TEST_ONLY=1 to source parser functions without
# automatically starting the Shiny application.
if (
  !identical(
    Sys.getenv(
      "STATCAL_TEST_ONLY"
    ),
    "1"
  )
) {
  shiny::shinyApp(
    ui = ui,
    server = server
  )
}
