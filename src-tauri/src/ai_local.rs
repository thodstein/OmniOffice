use serde::Serialize;
use serde_json::{json, Value};
use std::io::{Read, Write};
use std::net::{SocketAddr, TcpStream};
use std::time::Duration;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct LocalAiEngineStatus {
    pub id: String,
    pub name: String,
    pub endpoint: String,
    pub available: bool,
    pub detected_models: Vec<String>,
}

fn probe_port(port: u16) -> bool {
    let addr: SocketAddr = ([127, 0, 0, 1], port).into();
    TcpStream::connect_timeout(&addr, Duration::from_millis(220)).is_ok()
}

fn parse_local_endpoint(endpoint: &str) -> Result<(String, u16, String), String> {
    let trimmed = endpoint.trim().trim_end_matches('/');
    let without_scheme = trimmed
        .strip_prefix("http://")
        .ok_or_else(|| "Локальный ИИ поддерживает только безопасный локальный протокол http://127.0.0.1 или http://localhost.".to_string())?;

    let (host_port, base_path) = match without_scheme.find('/') {
        Some(idx) => (&without_scheme[..idx], &without_scheme[idx..]),
        None => (without_scheme, ""),
    };

    let (host, port_str) = match host_port.rsplit_once(':') {
        Some((h, p)) => (h, p),
        None => (host_port, "80"),
    };

    if host != "127.0.0.1" && host != "localhost" {
        return Err("В целях безопасности нативный мост разрешает обращения только к 127.0.0.1 / localhost.".to_string());
    }

    let port: u16 = port_str
        .parse()
        .map_err(|_| "Некорректный порт локального ИИ-сервера.".to_string())?;

    Ok((host.to_string(), port, base_path.to_string()))
}

fn http_local_request(
    host: &str,
    port: u16,
    method: &str,
    path: &str,
    body_json: Option<&str>,
    timeout_secs: u64,
) -> Result<String, String> {
    let addr: SocketAddr = ([127, 0, 0, 1], port).into();
    let mut stream = TcpStream::connect_timeout(&addr, Duration::from_secs(3))
        .map_err(|e| format!("Локальный ИИ-сервер (127.0.0.1:{port}) недоступен: {e}"))?;
    let _ = stream.set_read_timeout(Some(Duration::from_secs(timeout_secs)));
    let _ = stream.set_write_timeout(Some(Duration::from_secs(5)));

    let body = body_json.unwrap_or("");
    let request = if method == "POST" {
        format!(
            "POST {path} HTTP/1.1\r\nHost: {host}:{port}\r\nContent-Type: application/json\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{body}",
            body.len()
        )
    } else {
        format!(
            "GET {path} HTTP/1.1\r\nHost: {host}:{port}\r\nConnection: close\r\n\r\n"
        )
    };

    stream
        .write_all(request.as_bytes())
        .map_err(|e| format!("Ошибка отправки запроса в локальный ИИ: {e}"))?;

    let mut response_buf = Vec::new();
    stream
        .read_to_end(&mut response_buf)
        .map_err(|e| format!("Ошибка чтения ответа локального ИИ: {e}"))?;

    let raw = String::from_utf8_lossy(&response_buf).to_string();
    let body_part = raw
        .split_once("\r\n\r\n")
        .map(|(_, b)| b.to_string())
        .unwrap_or(raw);

    Ok(decode_chunked_if_needed(&body_part))
}

fn decode_chunked_if_needed(raw: &str) -> String {
    let trimmed = raw.trim();
    if trimmed.starts_with('{') || trimmed.starts_with('[') {
        return trimmed.to_string();
    }
    let mut out = String::new();
    let mut rest = trimmed;
    while let Some((size_line, after_size)) = rest.split_once("\r\n") {
        let size_hex = size_line.split(';').next().unwrap_or("").trim();
        let Ok(chunk_len) = usize::from_str_radix(size_hex, 16) else {
            return trimmed.to_string();
        };
        if chunk_len == 0 {
            break;
        }
        if after_size.len() < chunk_len {
            out.push_str(after_size);
            break;
        }
        out.push_str(&after_size[..chunk_len]);
        rest = after_size[chunk_len..].trim_start_matches("\r\n");
    }
    if out.is_empty() {
        trimmed.to_string()
    } else {
        out
    }
}

fn fetch_ollama_models(port: u16) -> Vec<String> {
    let Ok(body) = http_local_request("127.0.0.1", port, "GET", "/api/tags", None, 2) else {
        return Vec::new();
    };
    let Ok(val) = serde_json::from_str::<Value>(&body) else {
        return Vec::new();
    };
    val.get("models")
        .and_then(|m| m.as_array())
        .map(|arr| {
            arr.iter()
                .filter_map(|item| item.get("name").and_then(|n| n.as_str()).map(|s| s.to_string()))
                .take(12)
                .collect()
        })
        .unwrap_or_default()
}

fn fetch_openai_models(port: u16) -> Vec<String> {
    let Ok(body) = http_local_request("127.0.0.1", port, "GET", "/v1/models", None, 2) else {
        return Vec::new();
    };
    let Ok(val) = serde_json::from_str::<Value>(&body) else {
        return Vec::new();
    };
    val.get("data")
        .and_then(|m| m.as_array())
        .map(|arr| {
            arr.iter()
                .filter_map(|item| item.get("id").and_then(|n| n.as_str()).map(|s| s.to_string()))
                .take(12)
                .collect()
        })
        .unwrap_or_default()
}

/// Scans standard local AI ports (Ollama, LM Studio, Windows AI Foundry Local, llama.cpp).
pub fn detect_local_ai_engines() -> Vec<LocalAiEngineStatus> {
    let ollama_ok = probe_port(11434);
    let lm_studio_ok = probe_port(1234);
    let foundry_ok = probe_port(5272);
    let llamacpp_ok = probe_port(8080);

    vec![
        LocalAiEngineStatus {
            id: "ollama".to_string(),
            name: "Ollama (Локальные LLM)".to_string(),
            endpoint: "http://127.0.0.1:11434".to_string(),
            available: ollama_ok,
            detected_models: if ollama_ok { fetch_ollama_models(11434) } else { Vec::new() },
        },
        LocalAiEngineStatus {
            id: "windows-foundry".to_string(),
            name: "Windows AI Foundry Local / Phi Silica".to_string(),
            endpoint: "http://127.0.0.1:5272".to_string(),
            available: foundry_ok,
            detected_models: if foundry_ok { fetch_openai_models(5272) } else { Vec::new() },
        },
        LocalAiEngineStatus {
            id: "lm-studio".to_string(),
            name: "LM Studio (OpenAI API)".to_string(),
            endpoint: "http://127.0.0.1:1234".to_string(),
            available: lm_studio_ok,
            detected_models: if lm_studio_ok { fetch_openai_models(1234) } else { Vec::new() },
        },
        LocalAiEngineStatus {
            id: "llamacpp".to_string(),
            name: "llama.cpp Server".to_string(),
            endpoint: "http://127.0.0.1:8080".to_string(),
            available: llamacpp_ok,
            detected_models: if llamacpp_ok { fetch_openai_models(8080) } else { Vec::new() },
        },
    ]
}

/// Invokes a local OpenAI-compatible or Ollama endpoint over loopback with zero extra Rust crates.
pub fn invoke_local_ai(
    endpoint: &str,
    model: &str,
    system_prompt: &str,
    user_prompt: &str,
) -> Result<String, String> {
    let (host, port, base_path) = parse_local_endpoint(endpoint)?;
    let is_ollama_native = port == 11434 && !base_path.contains("/v1");

    let (req_path, payload) = if is_ollama_native {
        (
            "/api/chat".to_string(),
            json!({
                "model": model,
                "stream": false,
                "messages": [
                    { "role": "system", "content": system_prompt },
                    { "role": "user", "content": user_prompt }
                ]
            }),
        )
    } else {
        (
            "/v1/chat/completions".to_string(),
            json!({
                "model": model,
                "stream": false,
                "messages": [
                    { "role": "system", "content": system_prompt },
                    { "role": "user", "content": user_prompt }
                ]
            }),
        )
    };

    let body_str = payload.to_string();
    let response_text = http_local_request(&host, port, "POST", &req_path, Some(&body_str), 90)?;
    let parsed: Value = serde_json::from_str(&response_text)
        .map_err(|_| format!("Локальный ИИ вернул неожиданный формат ответа: {}", &response_text.chars().take(200).collect::<String>()))?;

    if let Some(content) = parsed
        .pointer("/message/content")
        .and_then(|v| v.as_str())
    {
        return Ok(content.trim().to_string());
    }
    if let Some(content) = parsed
        .pointer("/choices/0/message/content")
        .and_then(|v| v.as_str())
    {
        return Ok(content.trim().to_string());
    }
    if let Some(err_msg) = parsed.get("error").and_then(|e| e.as_str()) {
        return Err(format!("Ошибка локального ИИ: {err_msg}"));
    }

    Err("Локальная модель вернула пустой ответ.".to_string())
}

/// Launches Windows AI Copilot protocol on Windows 11 desktop natively.
pub fn launch_windows_copilot() -> Result<String, String> {
    #[cfg(target_os = "windows")]
    {
        let status = std::process::Command::new("cmd")
            .args(["/C", "start", "", "ms-copilot:"])
            .status()
            .map_err(|e| format!("Не удалось открыть Windows Copilot: {e}"))?;
        if status.success() {
            return Ok("Windows AI Copilot открыт. Запрос скопирован в буфер обмена — нажмите Ctrl+V.".to_string());
        }
        return Err("Windows Copilot не установлен или отключён в системе.".to_string());
    }
    #[cfg(not(target_os = "windows"))]
    {
        Ok("Запуск протокола ms-copilot: доступен в нативной сборке OmniOffice для Windows 11. В браузере и на Android используется Windows Foundry Local или Gemini Free Tier.".to_string())
    }
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SystemHardwareInfo {
    pub os: String,
    pub arch: String,
    pub logical_cores: usize,
    pub recommended_local_model: String,
    pub advisor_note: String,
}

/// Pure-std hardware advisor for selecting optimal local LLM quantization without extra crates.
pub fn get_system_hardware_info() -> SystemHardwareInfo {
    let os = std::env::consts::OS.to_string();
    let arch = std::env::consts::ARCH.to_string();
    let logical_cores = std::thread::available_parallelism()
        .map(|n| n.get())
        .unwrap_or(4);

    let (recommended_local_model, advisor_note) = if os == "android" {
        (
            "qwen2.5:1.5b".to_string(),
            "Мобильный ARM-профиль: оптимальны сверхлёгкие квантованные модели 1.5B–3B или облачный Gemini Free Tier.".to_string(),
        )
    } else if logical_cores >= 12 {
        (
            "qwen2.5:7b".to_string(),
            format!("Мощная рабочая станция ({logical_cores} потоков CPU): уверенно потянет 7B–8B локальные модели (qwen2.5:7b, llama3.2)."),
        )
    } else if logical_cores >= 6 {
        (
            "llama3.2".to_string(),
            format!("Средний профиль ({logical_cores} потоков CPU): рекомендуются быстрые модели 3B (llama3.2, phi3.5, qwen2.5:3b)."),
        )
    } else {
        (
            "phi3.5".to_string(),
            format!("Компактный профиль ({logical_cores} потоков CPU): рекомендуются модели Phi-3.5 mini / qwen2.5:1.5b или Gemini Free Tier."),
        )
    };

    SystemHardwareInfo {
        os,
        arch,
        logical_cores,
        recommended_local_model,
        advisor_note,
    }
}

