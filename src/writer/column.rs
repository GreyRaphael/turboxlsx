//! Compact Structure-of-Arrays (SoA) column representations for zero-boxing columnar storage.

const NONE_LEN: u32 = u32::MAX;

/// Contiguous arena for a column of nullable strings (1 heap buffer instead of N `String`s).
#[derive(Default)]
pub struct StringArena {
    data: String,
    spans: Vec<(u32, u32)>, // (start, len); len == NONE_LEN indicates empty/None
}

impl StringArena {
    pub fn with_capacity(rows: usize, avg_bytes: usize) -> Self {
        Self {
            data: String::with_capacity(rows.saturating_mul(avg_bytes)),
            spans: Vec::with_capacity(rows),
        }
    }

    #[inline]
    pub fn push(&mut self, s: &str) {
        let start = self.data.len() as u32;
        self.data.push_str(s);
        self.spans.push((start, s.len() as u32));
    }

    #[inline]
    pub fn push_none(&mut self) {
        self.spans.push((0, NONE_LEN));
    }

    #[inline]
    pub fn len(&self) -> usize {
        self.spans.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.spans.is_empty()
    }

    #[inline]
    pub fn get(&self, idx: usize) -> Option<&str> {
        let &(start, len) = self.spans.get(idx)?;
        if len == NONE_LEN {
            None
        } else {
            let s = start as usize;
            Some(&self.data[s..s + len as usize])
        }
    }
}

/// Heterogeneous cell value for mixed-type columns.
#[derive(Debug, Clone)]
pub enum CellValue {
    Empty,
    Int(i64),
    Float(f64),
    Bool(bool),
    Str(String),
    Date(i64),
    DateTime(f64),
}

/// Strongly typed columnar storage (enum-of-arrays).
pub enum ColumnData {
    Ints(Vec<i64>),
    Floats(Vec<f64>),
    Bools(Vec<bool>),
    Strings(StringArena),
    OptInts(Vec<Option<i64>>),
    OptFloats(Vec<Option<f64>>),
    OptBools(Vec<Option<bool>>),
    Dates(Vec<Option<i64>>),
    DateTimes(Vec<Option<f64>>),
    Mixed(Vec<CellValue>),
}

impl ColumnData {
    #[inline]
    pub fn len(&self) -> usize {
        match self {
            Self::Ints(v) => v.len(),
            Self::Floats(v) => v.len(),
            Self::Bools(v) => v.len(),
            Self::Strings(a) => a.len(),
            Self::OptInts(v) => v.len(),
            Self::OptFloats(v) => v.len(),
            Self::OptBools(v) => v.len(),
            Self::Dates(v) => v.len(),
            Self::DateTimes(v) => v.len(),
            Self::Mixed(v) => v.len(),
        }
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.len() == 0
    }
}
