from fastmcp import FastMCP
import win32com.client as win32
import os

# Inisialisasi MCP Server
mcp = FastMCP("WordPro")

def get_word():
    """Mengambil instance Word yang sedang terbuka atau buka baru"""
    try:
        # Gunakan Dispatch agar lebih kompatibel dengan berbagai versi Office
        word = win32.gencache.EnsureDispatch('Word.Application')
        word.Visible = True
        return word
    except Exception as e:
        return None

@mcp.tool()
def fix_margins_and_layout(top: float = 72, bottom: float = 72, left: float = 72, right: float = 72):
    """
    Memperbaiki margin dokumen.
    Input dalam points (72 points = 1 inci / 2.54 cm).
    Default: 1 inci di semua sisi.
    """
    word = get_word()
    if not word: return "Gagal menghubungkan ke Microsoft Word."
    try:
        doc = word.ActiveDocument
        doc.PageSetup.TopMargin = top
        doc.PageSetup.BottomMargin = bottom
        doc.PageSetup.LeftMargin = left
        doc.PageSetup.RightMargin = right
        return "Margin telah diperbarui ke standar."
    except Exception as e:
        return f"Error: {str(e)}. Pastikan ada dokumen yang terbuka."

@mcp.tool()
def add_page_numbers():
    """Menambahkan penomoran halaman di tengah bawah (footer)"""
    word = get_word()
    if not word: return "Gagal menghubungkan ke Microsoft Word."
    try:
        doc = word.ActiveDocument
        # 1 = wdHeaderFooterPrimary, 1 = Center Alignment
        footer = doc.Sections(1).Footers(1)
        footer.PageNumbers.Add(PageNumberAlignment=1, FirstPage=True)
        return "Penomoran halaman berhasil ditambahkan."
    except Exception as e:
        return f"Error: {str(e)}"

@mcp.tool()
def create_attendance_list(rows: int, title: str = "DAFTAR HADIR"):
    """Membuat tabel daftar hadir rapi di akhir dokumen"""
    word = get_word()
    if not word: return "Gagal menghubungkan ke Microsoft Word."
    try:
        doc = word.ActiveDocument
        
        # Tambah Judul
        rng = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        rng.Text = f"\n{title}\n"
        rng.Font.Bold = True
        rng.Font.Size = 14
        rng.ParagraphFormat.Alignment = 1 # Center
        
        # Tambah Tabel (No, Nama, Tanda Tangan)
        table_rng = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        table = doc.Tables.Add(table_rng, NumRows=rows + 1, NumColumns=3)
        table.Style = "Table Grid"
        
        # Set Lebar Kolom (No lebih kecil)
        table.Columns(1).PreferredWidthType = 3 # Points
        table.Columns(1).PreferredWidth = 40
        
        # Header Tabel
        headers = ["No", "Nama Lengkap", "Tanda Tangan"]
        for i, header in enumerate(headers):
            table.Cell(1, i+1).Range.Text = header
            table.Rows(1).Range.Font.Bold = True
            table.Cell(1, i+1).Range.ParagraphFormat.Alignment = 1
            
        return f"Tabel daftar hadir dengan {rows} baris berhasil dibuat."
    except Exception as e:
        return f"Error: {str(e)}"

@mcp.tool()
def fix_broken_formatting(font_name: str = "Times New Roman", font_size: int = 12):
    """
    Memperbaiki format dokumen secara otomatis:
    - Meratakan kanan-kiri (Justify)
    - Menstandarisasi Font dan Ukuran
    - Menghapus spasi paragraf yang berlebihan
    """
    word = get_word()
    if not word: return "Gagal menghubungkan ke Microsoft Word."
    try:
        doc = word.ActiveDocument
        content = doc.Content
        
        # 1. Standarisasi Font
        content.Font.Name = font_name
        content.Font.Size = font_size
        
        # 2. Perbaiki Paragraph (Justify & Spasi)
        for para in doc.Paragraphs:
            # 3 = wdAlignParagraphJustify
            para.Alignment = 3
            # Spasi baris 1.5 (18 points jika font 12)
            para.LineSpacingRule = 1 # wdLineSpace1pt5
            para.SpaceBefore = 0
            para.SpaceAfter = 6
            
        return f"Format dokumen telah diperbaiki (Font: {font_name}, Alignment: Justify)."
    except Exception as e:
        return f"Error: {str(e)}"

@mcp.tool()
def add_header(text: str):
    """Menambahkan teks ke Header (Kop Surat) di bagian atas setiap halaman"""
    word = get_word()
    if not word: return "Gagal menghubungkan ke Microsoft Word."
    try:
        doc = word.ActiveDocument
        header = doc.Sections(1).Headers(1).Range
        header.Text = text
        header.ParagraphFormat.Alignment = 1 # Center
        return "Header berhasil ditambahkan."
    except Exception as e:
        return f"Error: {str(e)}"

@mcp.tool()
def add_table_of_contents():
    """Menambahkan Daftar Isi otomatis di awal dokumen"""
    word = get_word()
    if not word: return "Gagal menghubungkan ke Microsoft Word."
    try:
        doc = word.ActiveDocument
        rng = doc.Range(0, 0)
        rng.InsertAfter("DAFTAR ISI\n\n")
        toc_rng = doc.Range(doc.Paragraphs(2).Range.Start, doc.Paragraphs(2).Range.Start)
        doc.TablesOfContents.Add(Range=toc_rng, UseHeadingStyles=True)
        return "Daftar Isi berhasil disisipkan."
    except Exception as e:
        return f"Error: {str(e)}"

if __name__ == "__main__":
    mcp.run()
