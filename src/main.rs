// pdf2xlsx: konversi PDF bertabel (nota/packing list) ke Excel dengan layout tabel dipertahankan.
// Garis tabel di PDF menjadi batas baris/kolom Excel; teks dan gambar diletakkan di sel yang sama.
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::io::Cursor;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};

use eframe::egui;
use pdfium_render::prelude::*;
use rust_xlsxwriter::{Format, FormatAlign, Image, Workbook};

const PX_PER_PT: f32 = 96.0 / 72.0;

enum Kind {
    Text(String),
    Img(Vec<u8>), // PNG
}

struct Item {
    x0: f32,
    y0: f32, // koordinat atas-ke-bawah, dalam pt
    x1: f32,
    y1: f32,
    kind: Kind,
}

impl Item {
    fn cx(&self) -> f32 {
        (self.x0 + self.x1) / 2.0
    }
    fn cy(&self) -> f32 {
        (self.y0 + self.y1) / 2.0
    }
}

/// Kelompokkan nilai yang berdekatan (<= tol), kembalikan rata-rata tiap kelompok, terurut.
fn cluster(mut v: Vec<f32>, tol: f32) -> Vec<f32> {
    v.sort_by(|a, b| a.partial_cmp(b).unwrap());
    let mut out: Vec<(f32, usize)> = Vec::new();
    for x in v {
        match out.last_mut() {
            Some((sum, n)) if (x - *sum / *n as f32).abs() <= tol => {
                *sum += x;
                *n += 1;
            }
            _ => out.push((x, 1)),
        }
    }
    out.into_iter().map(|(s, n)| s / n as f32).collect()
}

/// Huruf Cina/Jepang/Korea: tidak pernah dipisah spasi dari tetangganya.
fn is_cjk(c: char) -> bool {
    matches!(c as u32, 0x3000..=0x30FF | 0x3400..=0x4DBF | 0x4E00..=0x9FFF | 0xF900..=0xFAFF | 0xFF00..=0xFFEF)
}

fn band_index(bounds: &[(f32, f32)], c: f32) -> Option<usize> {
    bounds.iter().position(|&(a, b)| c >= a && c < b)
}

// pdfium.dll ditanam di exe supaya cukup satu file; diekstrak ke %TEMP%\pdf2xlsx saat start.
static PDFIUM_DLL: &[u8] = include_bytes!("../third_party/pdfium/bin/pdfium.dll");

fn extract_pdfium() -> std::io::Result<PathBuf> {
    let dir = std::env::temp_dir().join("pdf2xlsx");
    std::fs::create_dir_all(&dir)?;
    let dll = dir.join("pdfium.dll");
    let same = std::fs::metadata(&dll).map(|m| m.len() == PDFIUM_DLL.len() as u64).unwrap_or(false);
    if !same {
        std::fs::write(&dll, PDFIUM_DLL)?;
    }
    Ok(dir)
}

fn load_pdfium() -> Result<Pdfium, String> {
    let exe_dir = std::env::current_exe()
        .ok()
        .and_then(|p| p.parent().map(|d| d.to_path_buf()))
        .unwrap_or_else(|| PathBuf::from("."));
    let embedded = extract_pdfium().map_err(|e| format!("Gagal menyiapkan pdfium.dll di TEMP: {e}"));
    let bindings = embedded
        .and_then(|d| {
            Pdfium::bind_to_library(Pdfium::pdfium_platform_library_name_at_path(&d))
                .map_err(|e| e.to_string())
        })
        .or_else(|_| {
            Pdfium::bind_to_library(Pdfium::pdfium_platform_library_name_at_path(&exe_dir))
                .map_err(|e| e.to_string())
        })
        .or_else(|_| Pdfium::bind_to_system_library().map_err(|e| e.to_string()))
        .map_err(|e| format!("pdfium.dll tidak bisa dimuat: {e}"))?;
    Ok(Pdfium::new(bindings))
}

/// Konversi satu PDF ke satu sheet Excel. Mengembalikan jumlah baris yang ditulis.
fn convert(pdf_path: &Path, out_path: &Path) -> Result<usize, String> {
    let pdfium = load_pdfium()?;
    let doc = pdfium
        .load_pdf_from_file(pdf_path, None)
        .map_err(|e| format!("Gagal membuka PDF: {e}"))?;

    let mut wb = Workbook::new();
    let ws = wb.add_worksheet();
    let fmt = Format::new()
        .set_text_wrap()
        .set_align(FormatAlign::VerticalCenter)
        .set_align(FormatAlign::Center);
    let mut row_off: u32 = 0;

    for page in doc.pages().iter() {
        let ph = page.height().value;
        let mut items: Vec<Item> = Vec::new();
        let mut vx: Vec<f32> = Vec::new(); // garis vertikal (x)
        let mut hy: Vec<f32> = Vec::new(); // garis horizontal (y)

        for obj in page.objects().iter() {
            let Ok(b) = obj.bounds() else { continue };
            let (x0, x1) = (b.left().value, b.right().value);
            let (y0, y1) = (ph - b.top().value, ph - b.bottom().value); // balik sumbu y
            let (w, h) = (x1 - x0, y1 - y0);
            match &obj {
                PdfPageObject::Text(t) => {
                    let s = t.text().trim().to_string();
                    if std::env::var_os("PDF2XLSX_DEBUG").is_some() {
                        eprintln!("{x0:.1} {y0:.1} {x1:.1} {y1:.1} {:?}", t.text());
                    }
                    if !s.is_empty() {
                        items.push(Item { x0, y0, x1, y1, kind: Kind::Text(s) });
                    }
                }
                PdfPageObject::Image(im) => {
                    if let Ok(img) = im.get_raw_image() {
                        let mut buf = Vec::new();
                        if img.write_to(&mut Cursor::new(&mut buf), image::ImageFormat::Png).is_ok() {
                            items.push(Item { x0, y0, x1, y1, kind: Kind::Img(buf) });
                        }
                    }
                }
                PdfPageObject::Path(_) => {
                    // garis tabel = persegi panjang sangat tipis
                    if w <= 2.5 && h >= 8.0 {
                        vx.push((x0 + x1) / 2.0);
                    } else if h <= 2.5 && w >= 8.0 {
                        hy.push((y0 + y1) / 2.0);
                    }
                }
                _ => {}
            }
        }

        let mut xs = cluster(vx, 2.0);
        if xs.len() < 2 {
            // ponytail: tanpa garis tabel, kolom ditebak dari tepi kiri teks
            xs = cluster(items.iter().map(|i| i.x0).collect(), 8.0);
            xs.push(f32::MAX);
        }
        let cols: Vec<(f32, f32)> = xs.windows(2).map(|w| (w[0], w[1])).collect();
        let ys = cluster(hy, 2.0);
        let mut rows: Vec<(f32, f32)> = ys.windows(2).map(|w| (w[0], w[1])).collect();

        // teks/gambar di luar grid (judul, keterangan) -> baris tambahan hasil klaster y
        let outside: Vec<f32> = items
            .iter()
            .filter(|i| band_index(&rows, i.cy()).is_none())
            .map(|i| i.cy())
            .collect();
        for c in cluster(outside, 4.0) {
            let (mut a, mut b) = (f32::MAX, f32::MIN);
            for i in items.iter().filter(|i| (i.cy() - c).abs() <= 4.0) {
                a = a.min(i.y0);
                b = b.max(i.y1);
            }
            rows.push((a - 0.5, b + 0.5));
        }
        rows.sort_by(|p, q| p.0.partial_cmp(&q.0).unwrap());
        rows.dedup_by(|p, q| (p.0 - q.0).abs() < 1.0);

        // sel -> daftar item
        let mut cells: std::collections::BTreeMap<(usize, usize), Vec<&Item>> = Default::default();
        for it in &items {
            let r = match band_index(&rows, it.cy()) {
                Some(r) => r,
                None => {
                    // terdekat
                    let mut best = 0;
                    let mut d = f32::MAX;
                    for (k, &(a, b)) in rows.iter().enumerate() {
                        let dd = (it.cy() - (a + b) / 2.0).abs();
                        if dd < d {
                            d = dd;
                            best = k;
                        }
                    }
                    best
                }
            };
            let c = if it.cx() < cols[0].0 {
                0
            } else {
                band_index(&cols, it.cx()).unwrap_or(cols.len() - 1)
            };
            cells.entry((r, c)).or_default().push(it);
        }

        // ukuran baris/kolom mengikuti PDF
        for (c, &(a, b)) in cols.iter().enumerate() {
            if b.is_finite() {
                let px = ((b - a) * PX_PER_PT).round() as u16;
                ws.set_column_width_pixels(c as u16, u32::from(px.clamp(8, 1800)))
                    .map_err(|e| e.to_string())?;
            }
        }
        for (r, &(a, b)) in rows.iter().enumerate() {
            let px = ((b - a) * PX_PER_PT).round() as u16;
            ws.set_row_height_pixels(row_off + r as u32, u32::from(px.clamp(12, 545)))
                .map_err(|e| e.to_string())?;
        }

        for ((r, c), mut v) in cells {
            v.sort_by(|p, q| {
                (p.y0, p.x0)
                    .partial_cmp(&(q.y0, q.x0))
                    .unwrap_or(std::cmp::Ordering::Equal)
            });
            let (row, col) = (row_off + r as u32, c as u16);
            let mut text = String::new();
            let mut last: Option<(f32, f32)> = None; // (y0, x1) potongan teks sebelumnya
            for it in &v {
                match &it.kind {
                    Kind::Text(s) => {
                        if let Some((ly, lx1)) = last {
                            if (it.y0 - ly).abs() >= 3.0 {
                                text.push('\n');
                            } else if it.x0 - lx1 > 0.2 * (it.y1 - it.y0)
                                && !text.chars().last().is_some_and(is_cjk)
                                && !s.chars().next().is_some_and(is_cjk)
                            {
                                text.push(' '); // potongan beda font tanpa celah = satu kata
                            }
                        }
                        text.push_str(s);
                        last = Some((it.y0, it.x1));
                    }
                    Kind::Img(png) => {
                        let (cx0, cy0) = (cols[c].0, rows[r].0);
                        let wpx = ((it.x1 - it.x0) * PX_PER_PT).max(1.0);
                        let hpx = ((it.y1 - it.y0) * PX_PER_PT).max(1.0);
                        let img = Image::new_from_buffer(png)
                            .map_err(|e| e.to_string())?
                            .set_scale_to_size(wpx as u32, hpx as u32, false);
                        let xo = ((it.x0 - cx0.max(0.0)) * PX_PER_PT).max(0.0) as u32;
                        let yo = ((it.y0 - cy0) * PX_PER_PT).max(0.0) as u32;
                        ws.insert_image_with_offset(row, col, &img, xo, yo)
                            .map_err(|e| e.to_string())?;
                    }
                }
            }
            if !text.is_empty() {
                let val: Result<f64, _> = text.parse();
                match val {
                    Ok(n) if !text.starts_with('+') => ws.write_number_with_format(row, col, n, &fmt),
                    _ => ws.write_string_with_format(row, col, &text, &fmt),
                }
                .map_err(|e| e.to_string())?;
            }
        }
        row_off += rows.len() as u32;
    }

    wb.save(out_path).map_err(|e| format!("Gagal menyimpan Excel: {e}"))?;
    Ok(row_off as usize)
}

#[derive(Default)]
struct App {
    pdf: Option<PathBuf>,
    status: String,
    open_after: bool,
}

impl eframe::App for App {
    fn ui(&mut self, ui: &mut egui::Ui, _frame: &mut eframe::Frame) {
        STARTED.store(true, Ordering::SeqCst);
        // seret-lepas file PDF ke jendela
        let dropped = ui.ctx().input(|i| i.raw.dropped_files.first().map(|f| f.path().to_path_buf()));
        if let Some(p) = dropped {
            self.pdf = Some(p);
            self.status.clear();
        }

        egui::CentralPanel::default().show(ui, |ui| {
            ui.heading("PDF -> Excel (layout tabel dipertahankan)");
            ui.add_space(8.0);
            ui.horizontal(|ui| {
                if ui.button("Pilih PDF...").clicked() {
                    if let Some(p) = rfd::FileDialog::new().add_filter("PDF", &["pdf"]).pick_file() {
                        self.pdf = Some(p);
                        self.status.clear();
                    }
                }
                ui.label(
                    self.pdf
                        .as_ref()
                        .map(|p| p.display().to_string())
                        .unwrap_or_else(|| "(atau seret file PDF ke sini)".into()),
                );
            });
            ui.add_space(8.0);
            ui.checkbox(&mut self.open_after, "Buka Excel setelah selesai");
            ui.add_space(8.0);
            let enabled = self.pdf.is_some();
            if ui.add_enabled(enabled, egui::Button::new("Konversi ke Excel")).clicked() {
                let pdf = self.pdf.clone().unwrap();
                let mut dlg = rfd::FileDialog::new()
                    .add_filter("Excel", &["xlsx"])
                    .set_file_name(format!(
                        "{}.xlsx",
                        pdf.file_stem().unwrap_or_default().to_string_lossy()
                    ));
                if let Some(d) = pdf.parent() {
                    dlg = dlg.set_directory(d);
                }
                if let Some(out) = dlg.save_file() {
                    match convert(&pdf, &out) {
                        Ok(n) => {
                            self.status = format!("Selesai: {} baris -> {}", n, out.display());
                            if self.open_after {
                                let _ = std::process::Command::new("cmd")
                                    .args(["/C", "start", "", &out.to_string_lossy()])
                                    .spawn();
                            }
                        }
                        Err(e) => self.status = format!("Gagal: {e}"),
                    }
                }
            }
            ui.add_space(8.0);
            ui.label(&self.status);
        });
    }
}

const TITLE: &str = "pdf2xlsx by Rais Baladraf";
/// Jendela sudah pernah tergambar: kegagalan setelah ini bukan masalah renderer.
static STARTED: AtomicBool = AtomicBool::new(false);
/// Saat true, panic hanya dicatat ke log (percobaan renderer pertama), tidak dipopupkan.
static QUIET: AtomicBool = AtomicBool::new(false);

fn log_error(msg: &str) {
    let dir = std::env::temp_dir().join("pdf2xlsx");
    let _ = std::fs::create_dir_all(&dir);
    let _ = std::fs::write(dir.join("error.log"), msg);
}

/// Tanpa konsol (windows_subsystem), satu-satunya cara memberi tahu pengguna adalah dialog.
fn alert(msg: &str) {
    log_error(msg);
    rfd::MessageDialog::new()
        .set_level(rfd::MessageLevel::Error)
        .set_title(TITLE)
        .set_description(msg)
        .show();
}

fn run_gui(renderer: eframe::Renderer) -> eframe::Result {
    let opts = eframe::NativeOptions {
        renderer,
        viewport: egui::ViewportBuilder::default().with_inner_size([620.0, 220.0]),
        ..Default::default()
    };
    eframe::run_native(
        TITLE,
        opts,
        Box::new(|_cc| Ok(Box::new(App { open_after: true, ..Default::default() }))),
    )
}

fn main() {
    std::panic::set_hook(Box::new(|info| {
        let msg = format!("Program berhenti mendadak:\n{info}");
        if QUIET.load(Ordering::SeqCst) {
            log_error(&msg);
        } else {
            alert(&msg);
        }
    }));

    let args: Vec<String> = std::env::args().collect();
    // dipanggil ulang oleh diri sendiri bila OpenGL gagal
    if args.get(1).map(String::as_str) == Some("--wgpu") {
        if let Err(e) = run_gui(eframe::Renderer::Wgpu) {
            alert(&format!("Gagal membuka jendela (DirectX/wgpu):\n{e}\n\nCoba perbarui driver kartu grafis."));
            std::process::exit(1);
        }
        return;
    }
    // mode CLI: pdf2xlsx in.pdf [out.xlsx]
    if args.len() >= 2 {
        let inp = PathBuf::from(&args[1]);
        let out = args.get(2).map(PathBuf::from).unwrap_or_else(|| inp.with_extension("xlsx"));
        match convert(&inp, &out) {
            Ok(n) => println!("OK {} baris -> {}", n, out.display()),
            Err(e) => {
                eprintln!("{e}");
                std::process::exit(1);
            }
        }
        return;
    }

    // Percobaan 1: OpenGL (glow). Gagal sebelum jendela tergambar (driver lama, VM, Remote Desktop)
    // -> jalankan ulang diri sendiri dengan wgpu (DirectX 12). Event loop winit tak bisa dibuat dua kali
    // dalam satu proses, karena itu lewat proses baru.
    QUIET.store(true, Ordering::SeqCst);
    let first = std::panic::catch_unwind(|| run_gui(eframe::Renderer::Glow));
    QUIET.store(false, Ordering::SeqCst);
    let failed_early = !STARTED.load(Ordering::SeqCst)
        && match &first {
            Ok(Ok(())) => false,
            Ok(Err(e)) => {
                log_error(&format!("OpenGL gagal: {e}"));
                true
            }
            Err(_) => true,
        };
    if failed_early {
        if let Ok(exe) = std::env::current_exe() {
            if let Ok(st) = std::process::Command::new(exe).arg("--wgpu").status() {
                if st.success() {
                    return;
                }
            }
        }
        alert("Gagal membuka jendela dengan OpenGL maupun DirectX.\nCoba perbarui driver kartu grafis.\nRincian: %TEMP%\\pdf2xlsx\\error.log");
        std::process::exit(1);
    }
    if let Ok(Err(e)) = first {
        alert(&format!("Program berhenti:\n{e}"));
        std::process::exit(1);
    }
}
