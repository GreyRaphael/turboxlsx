use crate::error::{Result, TurboError};
use ahash::AHashMap;
use crc32fast::Hasher as Crc32Hasher;
use flate2::bufread::DeflateDecoder;
use flate2::write::DeflateEncoder;
use flate2::Compression;
use memmap2::Mmap;
use rawzip::{CompressionMethod, DataDescriptorOutput, ZipArchive, ZipArchiveEntryWayfinder, ZipArchiveWriter};
use std::fs::File;
use std::io::{BufRead, BufReader, BufWriter, Read, Write};
use std::path::Path;
use std::sync::Arc;

/// Backing byte storage for zero-copy ZIP reading.
pub enum ZipSource {
    Mmap(Mmap),
    Owned(Vec<u8>),
}

impl ZipSource {
    pub fn from_path(path: &Path) -> Result<Self> {
        let file = File::open(path)?;
        let len = file.metadata()?.len();
        if len == 0 {
            return Err(TurboError::Zip("Empty file".into()));
        }
        // For small files (< 256 KB), a single read avoids mmap syscall/page-fault overhead.
        if len < 256 * 1024 {
            let mut buf = Vec::with_capacity(len as usize);
            let mut f = file;
            f.read_to_end(&mut buf)?;
            Ok(Self::Owned(buf))
        } else {
            // SAFETY: File is read-only; standard mmap usage for immutable archive reading.
            let mmap = unsafe { Mmap::map(&file)? };
            Ok(Self::Mmap(mmap))
        }
    }

    pub fn from_bytes(bytes: Vec<u8>) -> Result<Self> {
        if bytes.is_empty() {
            return Err(TurboError::Zip("Empty bytes".into()));
        }
        Ok(Self::Owned(bytes))
    }

    #[inline]
    pub fn as_slice(&self) -> &[u8] {
        match self {
            Self::Mmap(m) => m,
            Self::Owned(v) => v,
        }
    }
}

#[derive(Clone, Copy)]
pub struct EntryMeta {
    pub wayfinder: ZipArchiveEntryWayfinder,
    pub method: CompressionMethod,
    pub uncompressed_size: u64,
}

/// Zero-copy indexed ZIP archive for fast random & streaming entry reads.
pub struct IndexedZip {
    source: Arc<ZipSource>,
    entries: AHashMap<String, EntryMeta>,
}

impl IndexedZip {
    pub fn open(source: ZipSource) -> Result<Self> {
        let source = Arc::new(source);
        let archive = ZipArchive::from_slice(source.as_slice())?;
        let mut entries = AHashMap::new();
        let mut iter = archive.entries();
        while let Some(entry) = iter.next_entry()? {
            if entry.is_dir() {
                continue;
            }
            let raw_name = entry.file_path();
            let normalized = raw_name.try_normalize()?;
            let name = normalized.as_ref().trim_start_matches('/').to_owned();
            entries.insert(
                name,
                EntryMeta {
                    wayfinder: entry.wayfinder(),
                    method: entry.compression_method(),
                    uncompressed_size: entry.uncompressed_size_hint(),
                },
            );
        }
        Ok(Self { source, entries })
    }

    #[cfg(test)]
    pub fn contains(&self, path: &str) -> bool {
        self.entries.contains_key(path)
    }

    /// Look up entry case-insensitively as fallback (some third-party generators vary casing).
    fn find_meta(&self, path: &str) -> Option<EntryMeta> {
        let clean = path.trim_start_matches('/');
        if let Some(&m) = self.entries.get(clean) {
            return Some(m);
        }
        let lower = clean.to_ascii_lowercase();
        self.entries
            .iter()
            .find(|(k, _)| k.to_ascii_lowercase() == lower)
            .map(|(_, &m)| m)
    }

    fn entry_raw_range(&self, meta: EntryMeta) -> Result<(usize, usize)> {
        let slice = self.source.as_slice();
        let archive = ZipArchive::from_slice(slice)?;
        let local = archive.get_entry(meta.wayfinder)?;
        let raw = local.data();
        let start = raw.as_ptr() as usize - slice.as_ptr() as usize;
        Ok((start, start + raw.len()))
    }

    /// Read an entire entry into memory (used for small XML files: workbook, rels, styles, sst).
    pub fn read_entry(&self, path: &str) -> Result<Vec<u8>> {
        let meta = self
            .find_meta(path)
            .ok_or_else(|| TurboError::Zip(format!("Missing ZIP entry: {path}")))?;
        let (start, end) = self.entry_raw_range(meta)?;
        let raw = &self.source.as_slice()[start..end];

        match meta.method {
            CompressionMethod::STORE => Ok(raw.to_vec()),
            CompressionMethod::DEFLATE => {
                let cap = (meta.uncompressed_size as usize).min(256 * 1024 * 1024);
                let mut out = Vec::with_capacity(cap);
                let mut decoder = DeflateDecoder::new(raw);
                decoder.read_to_end(&mut out)?;
                Ok(out)
            }
            other => Err(TurboError::Zip(format!(
                "Unsupported compression method {other:?} for {path}"
            ))),
        }
    }

    /// Open a `'static + Send` streaming reader over an entry (zero-copy Arc over mmap/bytes).
    pub fn open_entry_stream(&self, path: &str) -> Result<EntryStream> {
        let meta = self
            .find_meta(path)
            .ok_or_else(|| TurboError::Zip(format!("Missing ZIP entry: {path}")))?;
        let (start, end) = self.entry_raw_range(meta)?;
        let reader = ArcSliceReader {
            source: Arc::clone(&self.source),
            pos: start,
            end,
        };

        match meta.method {
            CompressionMethod::STORE => Ok(EntryStream::Stored(reader)),
            CompressionMethod::DEFLATE => Ok(EntryStream::Deflated(BufReader::with_capacity(
                64 * 1024,
                DeflateDecoder::new(reader),
            ))),
            other => Err(TurboError::Zip(format!(
                "Unsupported compression method {other:?} for {path}"
            ))),
        }
    }
}

/// Zero-copy `Read + BufRead` cursor over a byte range inside an `Arc<ZipSource>`.
pub struct ArcSliceReader {
    source: Arc<ZipSource>,
    pos: usize,
    end: usize,
}

impl Read for ArcSliceReader {
    #[inline]
    fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
        let slice = &self.source.as_slice()[self.pos..self.end];
        let n = slice.len().min(buf.len());
        buf[..n].copy_from_slice(&slice[..n]);
        self.pos += n;
        Ok(n)
    }
}

impl BufRead for ArcSliceReader {
    #[inline]
    fn fill_buf(&mut self) -> std::io::Result<&[u8]> {
        Ok(&self.source.as_slice()[self.pos..self.end])
    }

    #[inline]
    fn consume(&mut self, amt: usize) {
        self.pos = (self.pos + amt).min(self.end);
    }
}

pub enum EntryStream {
    Stored(ArcSliceReader),
    Deflated(BufReader<DeflateDecoder<ArcSliceReader>>),
}

impl Read for EntryStream {
    #[inline]
    fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
        match self {
            Self::Stored(s) => s.read(buf),
            Self::Deflated(r) => r.read(buf),
        }
    }
}

/// A pre-compressed ZIP entry ready for zero-recompression sequential assembly.
pub struct CompressedEntry {
    pub path: String,
    pub method: CompressionMethod,
    pub data: Vec<u8>,
    pub crc: u32,
    pub uncompressed_size: u64,
}

impl CompressedEntry {
    /// Compress raw bytes with the requested level (`0` = STORE, `1..=9` = DEFLATE via zlib-rs).
    pub fn from_raw(path: impl Into<String>, raw: &[u8], level: u32) -> Result<Self> {
        let mut crc_hasher = Crc32Hasher::new();
        crc_hasher.update(raw);
        let crc = crc_hasher.finalize();
        let uncompressed_size = raw.len() as u64;

        if level == 0 {
            Ok(Self {
                path: path.into(),
                method: CompressionMethod::STORE,
                data: raw.to_vec(),
                crc,
                uncompressed_size,
            })
        } else {
            let mut encoder = DeflateEncoder::new(Vec::with_capacity(raw.len() / 4), Compression::new(level));
            encoder.write_all(raw)?;
            let data = encoder.finish()?;
            Ok(Self {
                path: path.into(),
                method: CompressionMethod::DEFLATE,
                data,
                crc,
                uncompressed_size,
            })
        }
    }
}

/// Streaming compressor that accumulates compressed bytes in memory with O(1) uncompressed RAM.
pub struct StreamingCompressor {
    inner: CompressorKind,
    crc: Crc32Hasher,
    uncompressed_size: u64,
}

enum CompressorKind {
    Store(Vec<u8>),
    Deflate(DeflateEncoder<Vec<u8>>),
}

impl StreamingCompressor {
    pub fn new(level: u32) -> Self {
        let inner = if level == 0 {
            CompressorKind::Store(Vec::with_capacity(64 * 1024))
        } else {
            CompressorKind::Deflate(DeflateEncoder::new(
                Vec::with_capacity(64 * 1024),
                Compression::new(level),
            ))
        };
        Self {
            inner,
            crc: Crc32Hasher::new(),
            uncompressed_size: 0,
        }
    }

    #[inline]
    pub fn write_chunk(&mut self, bytes: &[u8]) -> Result<()> {
        if bytes.is_empty() {
            return Ok(());
        }
        self.crc.update(bytes);
        self.uncompressed_size += bytes.len() as u64;
        match &mut self.inner {
            CompressorKind::Store(v) => v.extend_from_slice(bytes),
            CompressorKind::Deflate(enc) => enc.write_all(bytes)?,
        }
        Ok(())
    }

    pub fn finish(self, path: impl Into<String>) -> Result<CompressedEntry> {
        let crc = self.crc.finalize();
        let uncompressed_size = self.uncompressed_size;
        let (method, data) = match self.inner {
            CompressorKind::Store(v) => (CompressionMethod::STORE, v),
            CompressorKind::Deflate(enc) => (CompressionMethod::DEFLATE, enc.finish()?),
        };
        Ok(CompressedEntry {
            path: path.into(),
            method,
            data,
            crc,
            uncompressed_size,
        })
    }
}

/// Write pre-compressed entries directly into any `Write` sink using `rawzip`.
pub fn write_zip_entries<W: Write>(sink: W, entries: &[CompressedEntry]) -> Result<()> {
    let mut archive = ZipArchiveWriter::new(sink);
    for item in entries {
        let (mut entry, _cfg) = archive
            .new_file(item.path.as_str())
            .compression_method(item.method)
            .start()?;
        entry.write_all(&item.data)?;
        entry.finish(DataDescriptorOutput::new(item.crc, item.uncompressed_size))?;
    }
    let mut sink = archive.finish()?;
    sink.flush()?;
    Ok(())
}

/// Convenience helper to write entries to a buffered file on disk.
pub fn write_zip_to_file(path: &Path, entries: &[CompressedEntry]) -> Result<()> {
    let file = File::create(path)?;
    let buf = BufWriter::with_capacity(256 * 1024, file);
    write_zip_entries(buf, entries)
}

/// Convenience helper to write entries into an in-memory `Vec<u8>`.
pub fn write_zip_to_vec(entries: &[CompressedEntry]) -> Result<Vec<u8>> {
    let est: usize = entries.iter().map(|e| e.data.len() + 128).sum();
    let mut out = Vec::with_capacity(est + 256);
    write_zip_entries(&mut out, entries)?;
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_zip_roundtrip_store_and_deflate() {
        let e1 = CompressedEntry::from_raw("a.txt", b"hello turboxlsx!", 1).unwrap();
        let mut stream = StreamingCompressor::new(1);
        stream.write_chunk(b"chunk1-").unwrap();
        stream.write_chunk(b"chunk2").unwrap();
        let e2 = stream.finish("sub/b.txt").unwrap();
        let e3 = CompressedEntry::from_raw("c.txt", b"stored raw", 0).unwrap();

        let bytes = write_zip_to_vec(&[e1, e2, e3]).unwrap();
        let zip = IndexedZip::open(ZipSource::from_bytes(bytes).unwrap()).unwrap();

        assert_eq!(zip.read_entry("a.txt").unwrap(), b"hello turboxlsx!");
        assert_eq!(zip.read_entry("sub/b.txt").unwrap(), b"chunk1-chunk2");
        assert_eq!(zip.read_entry("c.txt").unwrap(), b"stored raw");

        let mut s = String::new();
        zip.open_entry_stream("sub/b.txt").unwrap().read_to_string(&mut s).unwrap();
        assert_eq!(s, "chunk1-chunk2");
    }
}
