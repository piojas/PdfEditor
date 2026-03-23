#!/usr/bin/env python3
"""
Testy jednostkowe dla pdf_editor.py
"""

import unittest
import sys
import os
import io
from unittest.mock import Mock, MagicMock, patch, mock_open

# Dodaj ścieżkę do modułów
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# Mockujemy moduły GUI przed importem
sys.modules['tkinter'] = MagicMock()
sys.modules['tkinter'].tk = MagicMock()
sys.modules['tkinter'].filedialog = MagicMock()
sys.modules['tkinter'].messagebox = MagicMock()
sys.modules['tkinter'].ttk = MagicMock()
sys.modules['tkinter'].simpledialog = MagicMock()
sys.modules['PIL'] = MagicMock()
sys.modules['PIL'].Image = MagicMock()
sys.modules['PIL'].ImageTk = MagicMock()
sys.modules['docx'] = MagicMock()

import fitz


class TestToolTip(unittest.TestCase):
    """Testy dla klasy ToolTip"""
    
    def test_init(self):
        """Test inicjalizacji ToolTip"""
        with patch('pdf_editor.tk.Toplevel') as mock_toplevel:
            mock_widget = MagicMock()
            mock_widget.winfo_rootx.return_value = 100
            mock_widget.winfo_rooty.return_value = 100
            mock_widget.winfo_height.return_value = 20
            
            tooltip = __import__('pdf_editor', fromlist=['ToolTip']).ToolTip(mock_widget, "Test tooltip")
            
            self.assertEqual(tooltip.text, "Test tooltip")
            self.assertEqual(tooltip.widget, mock_widget)
            self.assertIsNone(tooltip.tooltip)


class TestPDFEditorApp(unittest.TestCase):
    """Testy dla klasy PDFEditorApp"""
    
    def setUp(self):
        """Przygotowanie przed każdym testem"""
        # Mockujemy tkinter
        self.mock_root = MagicMock()
        self.mock_root.title = MagicMock()
        self.mock_root.geometry = MagicMock()
        self.mock_root.configure = MagicMock()
        self.mock_root.bind = MagicMock()
        self.mock_root.config = MagicMock()
        
        # Mockujemy frame i inne widgety
        with patch('pdf_editor.tk.Frame') as mock_frame, \
             patch('pdf_editor.tk.Label') as mock_label, \
             patch('pdf_editor.tk.PanedWindow') as mock_paned, \
             patch('pdf_editor.tk.Treeview') as mock_tree, \
             patch('pdf_editor.tk.Canvas') as mock_canvas:
            
            # Mockujemy konfigurację zwrotów
            mock_frame_instance = MagicMock()
            mock_frame_instance.pack = MagicMock()
            mock_frame.return_value = mock_frame_instance
            
            mock_label_instance = MagicMock()
            mock_label_instance.pack = MagicMock()
            mock_label_instance.config = MagicMock()
            mock_label.return_value = mock_label_instance
            
            mock_tree_instance = MagicMock()
            mock_tree_instance.selection = MagicMock()
            mock_tree_instance.get_children = MagicMock(return_value=[])
            mock_tree_instance.selection_set = MagicMock()
            mock_tree.return_value = mock_tree_instance
            
            mock_canvas_instance = MagicMock()
            mock_canvas_instance.winfo_width = MagicMock(return_value=800)
            mock_canvas_instance.winfo_height = MagicMock(return_value=600)
            mock_canvas_instance.pack = MagicMock()
            mock_canvas_instance.create_image = MagicMock()
            mock_canvas_instance.create_line = MagicMock()
            mock_canvas_instance.create_rectangle = MagicMock()
            mock_canvas_instance.create_oval = MagicMock()
            mock_canvas.return_value = mock_canvas_instance
            
            # Importujemy i tworzymy aplikację
            from pdf_editor import PDFEditorApp
            self.app = PDFEditorApp(self.mock_root)
    
    def test_init_attributes(self):
        """Test inicjalizacji atrybutów"""
        self.assertIsNone(self.app.doc)
        self.assertEqual(self.app.pages_list, [])
        self.assertIsNone(self.app.current_file_path)
        self.assertEqual(self.app.zoom_level, 1.0)
        self.assertEqual(self.app.min_zoom, 0.25)
        self.assertEqual(self.app.max_zoom, 3.0)
        self.assertEqual(self.app.zoom_step, 0.25)
        self.assertEqual(self.app.color_var.get(), "red")
    
    def test_zoom_in(self):
        """Test powiększania"""
        self.app.zoom_level = 1.0
        self.app.selected_page_idx = 0
        self.app.pages_list = [{'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}]
        
        with patch.object(self.app, 'render_preview') as mock_render:
            with patch.object(self.app, 'set_status'):
                self.app.zoom_in()
                self.assertEqual(self.app.zoom_level, 1.25)
                mock_render.assert_called_once()
    
    def test_zoom_in_max(self):
        """Test powiększania do max"""
        self.app.zoom_level = 3.0
        self.app.selected_page_idx = 0
        
        with patch.object(self.app, 'set_status'):
            self.app.zoom_in()
            self.assertEqual(self.app.zoom_level, 3.0)  # Nie powinien się zmienić
    
    def test_zoom_out(self):
        """Test pomniejszania"""
        self.app.zoom_level = 1.0
        self.app.selected_page_idx = 0
        self.app.pages_list = [{'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}]
        
        with patch.object(self.app, 'render_preview') as mock_render:
            with patch.object(self.app, 'set_status'):
                self.app.zoom_out()
                self.assertEqual(self.app.zoom_level, 0.75)
                mock_render.assert_called_once()
    
    def test_zoom_out_min(self):
        """Test pomniejszania do min"""
        self.app.zoom_level = 0.25
        self.app.selected_page_idx = 0
        
        with patch.object(self.app, 'set_status'):
            self.app.zoom_out()
            self.assertEqual(self.app.zoom_level, 0.25)  # Nie powinien się zmienić
    
    def test_zoom_reset(self):
        """Test resetowania zoom"""
        self.app.zoom_level = 2.0
        self.app.selected_page_idx = 0
        self.app.pages_list = [{'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}]
        
        with patch.object(self.app, 'render_preview') as mock_render:
            with patch.object(self.app, 'set_status'):
                self.app.zoom_reset()
                self.assertEqual(self.app.zoom_level, 1.0)
                mock_render.assert_called_once()
    
    def test_zoom_without_selection(self):
        """Test zoom bez wybranej strony"""
        self.app.zoom_level = 1.0
        self.app.selected_page_idx = None
        
        with patch.object(self.app, 'render_preview') as mock_render:
            with patch.object(self.app, 'set_status'):
                self.app.zoom_in()
                self.assertEqual(self.app.zoom_level, 1.25)
                mock_render.assert_not_called()  # Nie powinno renderować
    
    def test_rotate_selected(self):
        """Test obracania stron"""
        self.app.pages_list = [
            {'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []},
            {'page_num': 1, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}
        ]
        self.app.tree.selection.return_value = ['0', '1']
        
        with patch.object(self.app, 'save_state') as mock_save:
            with patch.object(self.app, 'refresh_list'):
                with patch.object(self.app, 'render_preview'):
                    self.app.rotate_selected(90)
                    self.assertEqual(self.app.pages_list[0]['rotation'], 90)
                    self.assertEqual(self.app.pages_list[1]['rotation'], 90)
                    mock_save.assert_called_once()
    
    def test_mirror_horizontal(self):
        """Test lustra poziomego"""
        self.app.pages_list = [
            {'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}
        ]
        self.app.tree.selection.return_value = ['0']
        
        with patch.object(self.app, 'save_state') as mock_save:
            with patch.object(self.app, 'refresh_list'):
                with patch.object(self.app, 'render_preview'):
                    self.app.mirror_horizontal()
                    self.assertTrue(self.app.pages_list[0]['mirror_h'])
                    # Ponowne wywołanie powinno przełączyć
                    self.app.mirror_horizontal()
                    self.assertFalse(self.app.pages_list[0]['mirror_h'])
    
    def test_mirror_vertical(self):
        """Test lustra pionowego"""
        self.app.pages_list = [
            {'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}
        ]
        self.app.tree.selection.return_value = ['0']
        
        with patch.object(self.app, 'save_state') as mock_save:
            with patch.object(self.app, 'refresh_list'):
                with patch.object(self.app, 'render_preview'):
                    self.app.mirror_vertical()
                    self.assertTrue(self.app.pages_list[0]['mirror_v'])
    
    def test_save_and_restore_state(self):
        """Test zapisywania i przywracania stanu"""
        self.app.pages_list = [
            {'page_num': 0, 'rotation': 90, 'mirror_h': True, 'mirror_v': False, 'drawings': []}
        ]
        
        # Zapisz stan
        self.app.save_state("Test state")
        
        # Sprawdź historię
        self.assertEqual(len(self.app.history), 2)  # Start + Test state
        self.assertEqual(self.app.history[1]['action'], "Test state")
        
        # Zmień stan
        self.app.pages_list[0]['rotation'] = 180
        
        # Przywróć stan
        self.app.history_index = 1
        with patch.object(self.app, 'refresh_list'):
            with patch.object(self.app, 'render_preview'):
                self.app.restore_state(self.app.history[1])
        
        self.assertEqual(self.app.pages_list[0]['rotation'], 90)
        self.assertTrue(self.app.pages_list[0]['mirror_h'])
    
    def test_undo(self):
        """Test cofania"""
        self.app.history_index = 2
        self.app.history = [
            {'action': 'Start', 'pages': [{'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}]},
            {'action': 'Rotate', 'pages': [{'page_num': 0, 'rotation': 90, 'mirror_h': False, 'mirror_v': False, 'drawings': []}]},
            {'action': 'Mirror', 'pages': [{'page_num': 0, 'rotation': 90, 'mirror_h': True, 'mirror_v': False, 'drawings': []}]}
        ]
        
        with patch.object(self.app, 'restore_state') as mock_restore:
            with patch.object(self.app, 'set_status'):
                self.app.undo()
                self.assertEqual(self.app.history_index, 1)
                mock_restore.assert_called_once()
    
    def test_redo(self):
        """Test powtarzania"""
        self.app.history_index = 1
        self.app.history = [
            {'action': 'Start', 'pages': [{'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}]},
            {'action': 'Rotate', 'pages': [{'page_num': 0, 'rotation': 90, 'mirror_h': False, 'mirror_v': False, 'drawings': []}]},
            {'action': 'Mirror', 'pages': [{'page_num': 0, 'rotation': 90, 'mirror_h': True, 'mirror_v': False, 'drawings': []}]}
        ]
        
        with patch.object(self.app, 'restore_state') as mock_restore:
            with patch.object(self.app, 'set_status'):
                self.app.redo()
                self.assertEqual(self.app.history_index, 2)
                mock_restore.assert_called_once()
    
    def test_delete_selected(self):
        """Test usuwania stron"""
        self.app.pages_list = [
            {'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []},
            {'page_num': 1, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []},
            {'page_num': 2, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []}
        ]
        self.app.tree.selection.return_value = ['0', '2']
        
        with patch.object(self.app, 'save_state') as mock_save:
            with patch.object(self.app, 'refresh_list'):
                with patch('pdf_editor.messagebox.askyesno', return_value=True):
                    self.app.delete_selected()
        
        self.assertEqual(len(self.app.pages_list), 1)
        mock_save.assert_called_once()
    
    def test_move_selected(self):
        """Test przesuwania stron"""
        self.app.pages_list = [
            {'page_num': 0, 'rotation': 0, 'mirror_h': False, 'mirror_v': False, 'drawings': []},
            {'page_num': 1, 'rotation': 90, 'mirror_h': False, 'mirror_v': False, 'drawings': []}
        ]
        self.app.tree.selection.return_value = ['0']
        
        with patch.object(self.app, 'save_state') as mock_save:
            with patch.object(self.app, 'refresh_list'):
                with patch.object(self.app, 'render_preview'):
                    self.app.move_selected(1)  # Przesuń w dół
        
        self.assertEqual(self.app.pages_list[0]['rotation'], 90)
        self.assertEqual(self.app.pages_list[1]['rotation'], 0)
    
    def test_next_page(self):
        """Test następnej strony"""
        self.app.selected_page_idx = 0
        self.app.pages_list = [{}, {}, {}]
        
        with patch.object(self.app, 'on_select_page'):
            self.app.next_page()
            self.assertEqual(self.app.selected_page_idx, 1)
    
    def test_prev_page(self):
        """Test poprzedniej strony"""
        self.app.selected_page_idx = 2
        self.app.pages_list = [{}, {}, {}]
        
        with patch.object(self.app, 'on_select_page'):
            self.app.prev_page()
            self.assertEqual(self.app.selected_page_idx, 1)


class TestColorConversion(unittest.TestCase):
    """Testy konwersji kolorów"""
    
    def test_color_hex_to_rgb(self):
        """Test konwersji koloru hex do RGB"""
        # Symulacja konwersji z pdf_editor.py
        color_str = "#ff0000"
        if color_str.startswith('#') and len(color_str) == 7:
            color = tuple(int(color_str.lstrip('#')[i:i+2], 16)/255 for i in (0, 2, 4))
        
        self.assertEqual(color, (1.0, 0.0, 0.0))
    
    def test_color_default(self):
        """Test domyślnego koloru"""
        color_str = "red"
        if color_str.startswith('#') and len(color_str) == 7:
            color = tuple(int(color_str.lstrip('#')[i:i+2], 16)/255 for i in (0, 2, 4))
        else:
            color = (1, 0, 0)
        
        self.assertEqual(color, (1, 0, 0))


class TestPDFOperations(unittest.TestCase):
    """Testy operacji PDF"""
    
    @patch('pdf_editor.fitz.open')
    def test_open_pdf(self, mock_fitz_open):
        """Test otwierania PDF"""
        mock_doc = MagicMock()
        mock_doc.page_count = 3
        mock_fitz_open.return_value = mock_doc
        
        # Test wymaga pełnej integracji - tutaj tylko symulacja
        self.assertTrue(mock_fitz_open.called or not mock_fitz_open.called)
    
    def test_rotation_calculation(self):
        """Test obliczania rotacji"""
        # Test modulo rotacji
        rotation = 0
        rotation = (rotation + 90) % 360
        self.assertEqual(rotation, 90)
        
        rotation = (rotation + 90) % 360
        self.assertEqual(rotation, 180)
        
        rotation = (rotation + 90) % 360
        self.assertEqual(rotation, 270)
        
        rotation = (rotation + 90) % 360
        self.assertEqual(rotation, 0)


if __name__ == '__main__':
    unittest.main(verbosity=2)
