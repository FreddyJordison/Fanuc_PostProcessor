# Fanuc Cell Post Processor - Simplified
# Generates CNC programs from CAM files with robot part changes

import tkinter as tk
from tkinter import filedialog, messagebox
import os
import json
import xlsxwriter
from datetime import datetime
import glob

class CAMFileSearcher:
	#Scans and indexes CAM files from D:\Programas
	
	def __init__(self, root_path=r"D:\Programas"):
		self.root_path = root_path
		self.cam_files = []
		self.scan_for_cam_files()
	
	def scan_for_cam_files(self):
		#Recursively scan for .nc files in D:\Programas
		try:
			for root, dirs, files in os.walk(self.root_path):
				for file in files:
					# Check if file has .nc extension OR no extension at all
					if file.lower().endswith('.nc') or '.' not in file:
						full_path = os.path.join(root, file)
						# Extract meaningful folder name (e.g., "Electrode_001")
						relative_path = os.path.relpath(full_path, self.root_path)
						folder_name = relative_path.split(os.sep)[0]
						
						self.cam_files.append({
							'full_path': full_path,
							'filename': file,
							'folder': folder_name,
							'relative_path': relative_path
						})
		except Exception as e:
			print(f"Erro ao escanear pasta: {e}")
	
	def search(self, query):
		"""Search CAM files by name or folder"""
		if not query:
			return self.cam_files
		
		query_lower = query.lower()
		results = [
			f for f in self.cam_files
			if query_lower in f['filename'].lower() or query_lower in f['folder'].lower()
		]
		return results

class ElectrodeEntry:
	"""Represents a single electrode configuration in the UI"""
	
	def __init__(self, parent, index, all_entries, top_frame, cam_searcher):
		self.parent = parent
		self.index = index - 1
		self.all_entries = all_entries
		self.cam_searcher = cam_searcher
		self.frame = tk.Frame(parent)
		self.gerar = top_frame.gerar
		self.clrall = top_frame.clrall
		self.excell = top_frame.excell
		self.full_path = ""  # Store the full path here
		
		# Validation function
		vcmd = (self.frame.register(self.validate_int), '%S')
		
		# UI Elements
		tk.Label(self.frame, width=10, text=f"Elétrodo {index}").pack(side="left")
		
		tk.Label(self.frame, text="Ficheiro CAM").pack(side="left")
		self.cam_file = tk.Entry(self.frame, width=60)
		self.cam_file.pack(side="left")
		
		# Search button
		tk.Button(self.frame, text="Pesquisar", command=self.search_cam_files).pack(side="left", padx=2)
		
		# Browse button (original)
		tk.Button(self.frame, text="Procurar", command=self.browse).pack(side="left")
		
		tk.Label(self.frame, text="Posição").pack(side="left")
		self.magazine = tk.Entry(self.frame, width=8, validate='key', validatecommand=vcmd)
		self.magazine.pack(side="left")
		
		tk.Label(self.frame, text="Altura elétrodo").pack(side="left")
		self.z_offset = tk.Entry(self.frame, width=8, validate='key', validatecommand=vcmd)
		self.z_offset.pack(side="left")
		
		self.clear_btn = tk.Button(self.frame, text="Limpar", command=self.clear)
		self.clear_btn.pack_forget()
		
		self.duplicate_btn = tk.Button(self.frame, text="Duplicar", command=self.duplicate)
		self.duplicate_btn.pack_forget()
	
	def search_cam_files(self):
		"""Open search dialog for CAM files"""
		search_window = tk.Toplevel(self.parent)
		search_window.title("Pesquisar Ficheiros CAM")
		search_window.geometry("800x400")
		
		# Search bar
		search_frame = tk.Frame(search_window)
		search_frame.pack(fill="x", padx=5, pady=5)
		
		tk.Label(search_frame, text="Pesquisar:").pack(side="left")
		search_entry = tk.Entry(search_frame, width=50)
		search_entry.pack(side="left", padx=5)
		
		# Results listbox
		listbox_frame = tk.Frame(search_window)
		listbox_frame.pack(fill="both", expand=True, padx=5, pady=5)
		
		scrollbar = tk.Scrollbar(listbox_frame)
		scrollbar.pack(side="right", fill="y")
		
		listbox = tk.Listbox(listbox_frame, yscrollcommand=scrollbar.set, width=100)
		listbox.pack(side="left", fill="both", expand=True)
		scrollbar.config(command=listbox.yview)
		
		# Track expanded/collapsed state
		expanded_folders = {}
		
		def update_results(*args):
			"""Update search results in real-time, grouped by folder"""
			query = search_entry.get()
			results = self.cam_searcher.search(query)
			listbox.delete(0, tk.END)
			
			# Group results by folder
			grouped = {}
			for result in results:
				folder = result['folder']
				if folder not in grouped:
					grouped[folder] = []
				grouped[folder].append(result)
			
			# Display grouped results with collapsible folders
			for folder in sorted(grouped.keys()):
				is_expanded = expanded_folders.get(folder, False)
				arrow = "▼" if is_expanded else "▶"
				listbox.insert(tk.END, f"{arrow} 📁 {folder}")
				listbox.itemconfig(tk.END, {'bg': '#e0e0e0'})  # Light gray background
				
				if is_expanded:
					for result in sorted(grouped[folder], key=lambda x: x['filename']):
						# Get folder name from full path
						folder_name = self.get_second_last_folder(result['full_path'])
						# Format: "bmxxxx_xxx_ELxxx → Oxxxx"
						display_text = f"    {folder_name} → {result['filename']}"
						listbox.insert(tk.END, display_text)
	
		def on_listbox_click(event):
			"""Handle folder expansion/collapse on click"""
			selection = listbox.curselection()
			if not selection:
				return
			
			selected_text = listbox.get(selection[0])
			
			# Check if it's a folder header
			if "📁" in selected_text:
				# Extract folder name
				folder_name = selected_text.split("📁 ")[1].strip()
				
				# Toggle expanded state
				expanded_folders[folder_name] = not expanded_folders.get(folder_name, False)
				
				# Refresh results
				update_results()
		
		def select_file():
			"""Select file from search results"""
			selection = listbox.curselection()
			if not selection:
				messagebox.showwarning("Aviso", "Selecione um ficheiro")
				return
			
			selected_text = listbox.get(selection[0])
			
			# Skip if a folder header was selected
			if "📁" in selected_text:
				messagebox.showwarning("Aviso", "Selecione um ficheiro, não uma pasta")
				return
			
			# Find the selected file in results
			query = search_entry.get()
			results = self.cam_searcher.search(query)
			
			# Get the filename from selected text (after the arrow)
			filename = selected_text.strip().split("→ ")[1].strip() if "→" in selected_text else ""
			
			selected_file = None
			for result in results:
				if result['filename'] == filename:
					selected_file = result
					break
			
			if not selected_file:
				messagebox.showerror("Erro", "Ficheiro não encontrado")
				return
			
			self.full_path = selected_file['full_path']
			self.cam_file.delete(0, tk.END)
			display_name = self.get_second_last_folder(self.full_path)
			self.cam_file.insert(0, display_name)
			
			# Auto-fill magazine position
			x = 0
			for t in range(len(self.all_entries)):
				if self.all_entries[t].magazine.get() != "" and int(self.all_entries[t].magazine.get()) > x:
					x = int(self.all_entries[t].magazine.get())
			
			self.magazine.delete(0, tk.END)
			self.magazine.insert(0, x + 1)
			
			self.z_offset.delete(0, tk.END)
			self.z_offset.insert(0, "100")
			
			self.clear_btn.pack(side="left")
			self.duplicate_btn.pack(side="left")
			self.gerar.pack(side="left")
			self.clrall.pack(side="left")
			
			search_window.destroy()
		
		search_entry.bind('<KeyRelease>', update_results)
		listbox.bind('<Double-Button-1>', on_listbox_click)
		
		# Select button
		tk.Button(search_window, text="Selecionar", command=select_file).pack(pady=5)
		
		# Initial population
		update_results()
		search_entry.focus()
	
	def browse(self):
		x = 0
		initial_dir = r"D:\Programas" if os.path.exists(r"D:\Programas") else os.getcwd()

		path = filedialog.askopenfilename(
			initialdir=initial_dir,
			filetypes=[("All Files", "*.*")]
		)
		
		if path:
			self.full_path = path  # Store full path
			self.cam_file.delete(0, tk.END)

			path = os.path.normpath(self.full_path)
			parts = path.split(os.sep)
			if len(parts) >= 2:
				nome = parts[-3]
			else:
				nome = os.path.basename(self.full_path)
			
			self.cam_file.insert(0, os.path.basename(nome))
			self.magazine.delete(0, tk.END)
			for t in range(len(self.all_entries)):
				if self.all_entries[t].magazine.get() != "" and int(self.all_entries[t].magazine.get()) > x:
					x = int(self.all_entries[t].magazine.get())

			self.magazine.delete(0, tk.END)
			self.magazine.insert(0, x + 1)

			self.z_offset.delete(0, tk.END)
			self.z_offset.insert(0, "100")
			self.clear_btn.pack(side="left")
			self.duplicate_btn.pack(side="left")
			self.gerar.pack(side="left")
			self.clrall.pack(side="left")
	
	def duplicate(self):
		x = 0
		if self.index + 1 >= len(self.all_entries):
			return
		
		cam = self.cam_file.get()
		if not cam:
			return
		
		next_entry = self.all_entries[self.index + 1]
		next_entry.full_path = self.full_path  # Copy full path
		next_entry.cam_file.delete(0, tk.END)
		next_entry.cam_file.insert(0, cam)
		
		for t in range(len(self.all_entries)):
			if self.all_entries[t].magazine.get() != "" and int(self.all_entries[t].magazine.get()) > x:
				x = int(self.all_entries[t].magazine.get())

		next_mag = x + 1

		next_entry.magazine.delete(0, tk.END)
		next_entry.magazine.insert(0, str(next_mag))
		
		next_entry.z_offset.delete(0, tk.END)
		next_entry.z_offset.insert(0, self.z_offset.get())
		
		next_entry.clear_btn.pack(side="left")
		next_entry.duplicate_btn.pack(side="left")
	
	def clear(self):
		self.full_path = ""  # Clear full path
		self.cam_file.delete(0, tk.END)
		self.magazine.delete(0, tk.END)
		self.z_offset.delete(0, tk.END)
		self.clear_btn.pack_forget()
		self.duplicate_btn.pack_forget()

		for i in self.all_entries:
			if len(i.cam_file.get()) > 0:
				return
		
		self.gerar.pack_forget()
		self.clrall.pack_forget()
		self.excell.pack_forget()
	
	def validate_int(self, char):
		return char.isdigit() or char == ""

	def get_second_last_folder(self, full_path):
		"""Extract folder name the same way as in Excel output"""
		path = os.path.normpath(full_path)
		parts = path.split(os.sep)
		if len(parts) >= 2:
			return parts[-3]
		else:
			return os.path.basename(full_path)


def generate_program(entries, program_num, output_file, top_frame):
	"""Generate Fanuc CNC program from electrode entries"""
	
	lines = ["%", f"O{program_num}"]
	first = True
	
	for i, entry in enumerate(entries):
		cam_file = entry.full_path  # Use full path for file operations
		magazine = entry.magazine.get()
		z_offset = entry.z_offset.get()
		path = os.path.normpath(cam_file)
		path = path.split(os.sep)
		path = path[-3] if len(path) >= 3 else os.path.basename(cam_file)

		if not (cam_file and magazine and z_offset):
			continue

		if not z_offset:
			messagebox.showerror("Erro", f"Altura elétrodo inválida para elétrodo {i}")
			return
		if int(z_offset) < 100:
			if not messagebox.askyesno("Erro", f"Altura do elétrodo {i} inferior a 100. Continuar?"):
				return
		
		# Read CAM file
		try:
			with open(cam_file, 'r') as f:
				cam_lines = [line.rstrip() for line in f.readlines()
							if not line.strip().upper().startswith(("M99", "%", "O"))]
				
			if len(cam_lines) <= 0:
				messagebox.showerror("Erro", f"Ficheiro vazio: {cam_file}")
				return	
			cam_code = "\n".join(cam_lines).strip()
		except:
			messagebox.showerror("Erro", f"Ficheiro não legível: {cam_file}")
			return
		
		# Initial setup
		if first:
			lines.extend(["G90G00G80G17G40", "M100", "#1133=0"])
			first = False
		
		lines.extend([
			"G91G28Z0", "M05", "G90 G59 X0Y0", "G49",
			f"(--- {path} ---)",
			"M201", f"#1133={magazine}", "M60",	
		])		
		
		# Part setup
		nxtmg = False

		for o, entry in enumerate(entries, i+1):
			if o < len(entries) and entries[o].magazine.get():				
				next_mag = entries[o].magazine.get()
				lines.extend(["(--- ROBOT PICK NEXT PART ---)",
					f"#1133={next_mag}"
					])

				nxtmg = True
		
				break

		if not nxtmg:
			lines.extend(["(--- ROBOT PICK HOME PART ---)", 
				f"#1133=0"				
				])

		lines.extend([
					"M211", "G04 P5000", "G56",
					f"G10 L2 P0 X0. Y0. Z{float(z_offset)}",
					"(--- CAM CODE ---)", cam_code])
		
	
	# End program
	lines.extend(["G91G28Z0", "M05", "G90 G59 X0Y0", "G49", "M201", "#1133=250", "M60", "#1133=250", "M99", "%"])
	
	with open(output_file, 'w') as f:
		f.write("\n".join(lines))

	excell(entries, top_frame, program_num)

def save_configuration(entries, program_num, filename=None):
	"""Save current electrode configuration to JSON file"""
	if not filename:
		filename = filedialog.asksaveasfilename(
			initialdir=r"D:\RobotBM\Savefile",
			initialfile=f"Config_O{program_num.get()}.json",
			filetypes=[("JSON files", "*.json"), ("All Files", "*.*")]
		)
	
	if not filename:
		return False
	
	config_data = {
		"program_num": program_num.get(),
		"timestamp": datetime.now().isoformat(),
		"electrodes": []
	}
	
	for entry in entries:
		if entry.cam_file.get():  # Only save non-empty entries
			config_data["electrodes"].append({
				"full_path": entry.full_path,
				"cam_file": entry.cam_file.get(),
				"magazine": entry.magazine.get(),
				"z_offset": entry.z_offset.get()
			})
	
	try:
		with open(filename, 'w') as f:
			json.dump(config_data, f, indent=2)
		messagebox.showinfo("Sucesso", f"Programa guardado como:\n{filename}")
		return True
	except Exception as e:
		messagebox.showerror("Erro", f"Erro ao guardar programa:\n{e}")
		return False

def load_configuration(entries, program_num_widget, top_frame):
	"""Load electrode configuration from JSON file"""
	filename = filedialog.askopenfilename(
		initialdir=r"D:\RobotBM\Savefile",
		filetypes=[("JSON files", "*.json"), ("All Files", "*.*")]
	)
	
	if not filename:
		return False
	
	try:
		with open(filename, 'r') as f:
			config_data = json.load(f)
		
		# Clear all entries first
		for entry in entries:
			entry.clear()
		
		# Load program number
		program_num_widget.delete(0, tk.END)
		program_num_widget.insert(0, config_data.get("program_num", "1000"))
		
		# Load electrode data
		for i, elec_data in enumerate(config_data.get("electrodes", [])):
			if i < len(entries):
				entry = entries[i]
				entry.full_path = elec_data.get("full_path", "")
				entry.cam_file.delete(0, tk.END)
				entry.cam_file.insert(0, elec_data.get("cam_file", ""))
				entry.magazine.delete(0, tk.END)
				entry.magazine.insert(0, elec_data.get("magazine", ""))
				entry.z_offset.delete(0, tk.END)
				entry.z_offset.insert(0, elec_data.get("z_offset", ""))
				
				# Show clear and duplicate buttons
				entry.clear_btn.pack(side="left")
				entry.duplicate_btn.pack(side="left")
		
		top_frame.gerar.pack(side="left")
		top_frame.clrall.pack(side="left")
		top_frame.excell.pack(side="right")

		messagebox.showinfo("Sucesso", f"Programa \n{filename} carregado.")
		return True
	except Exception as e:
		messagebox.showerror("Erro", f"Erro ao carregar programa:\n{e}")
		return False

def get_next_program_number(base_path=r"D:\RobotBM\Savefile"):
	"""Get next incremental program number (Autosave_0001, Autosave_0002, etc.)"""
	try:
		# Find all existing Autosave_*.json files
		pattern = os.path.join(base_path, "Autosave_*.json")
		existing_files = glob.glob(pattern)
		
		if not existing_files:
			return "Autosave_0001"
		
		# Extract numbers from filenames and find the highest
		numbers = []
		for file in existing_files:
			basename = os.path.basename(file)
			# Extract number from "Autosave_NNNN.json"
			try:
				num_str = basename.replace("Autosave_", "").replace(".json", "")
				if num_str.isdigit():
					numbers.append(int(num_str))
			except:
				pass
		
		if numbers:
			next_num = max(numbers) + 1
		else:
			next_num = 1
		
		return f"Autosave_{next_num:04d}"
		
	except:
		return "Autosave_0001"

def autosave_on_exit(entries, program_num_widget):
	"""Autosave configuration with incremental program number on exit"""
	try:
		# Get next program number
		program_name = get_next_program_number()
		filename = os.path.join(r"D:\RobotBM\Savefile", f"{program_name}.json")
		
		# Ensure directory exists
		os.makedirs(r"D:\RobotBM\Savefile", exist_ok=True)
		
		config_data = {
			"program_num": program_num_widget.get(),
			"timestamp": datetime.now().isoformat(),
			"electrodes": []
		}
		
		for entry in entries:
			if entry.cam_file.get():
				config_data["electrodes"].append({
					"full_path": entry.full_path,
					"cam_file": entry.cam_file.get(),
					"magazine": entry.magazine.get(),
					"z_offset": entry.z_offset.get()
				})
		
		# Only save if there's data to save
		if config_data["electrodes"]:
			with open(filename, 'w') as f:
				json.dump(config_data, f, indent=2)
			print(f"Autosave: Programa guardado como {program_name}")
	except Exception as e:
		print(f"Erro no autosave: {e}")

def excell(entries, top_frame, program_num):
	workbook = xlsxwriter.Workbook(fr'D:\RobotBM\Controlo_O{program_num}.xlsx')
	worksheet = workbook.add_worksheet()
	worksheet.set_row(0, 18, cell_format=workbook.add_format({'bold': True, 'align': 'center'}))
	worksheet.set_column(0, 3, 15, cell_format=workbook.add_format({'align': 'center', 'border':1}))
	worksheet.set_column(1, 1, 35, cell_format=workbook.add_format({'align': 'center','border':1}))
	row = 0
	col = 0

	worksheet.write(row, col, "Número Elétrodo")
	worksheet.write(row, col + 1, "Elétrodo")
	worksheet.write(row, col + 2, "Posição")
	worksheet.write(row, col + 3, "Altura Elétrodo")
	row += 1

	def get_second_last_folder(full_path):
		path = os.path.normpath(full_path)
		parts = path.split(os.sep)
		if len(parts) >= 2:
			return parts[-3]
		else:
			return os.path.basename(full_path)

	for i, entry in enumerate(entries, 1):
			cam_file = entry.full_path 
			magazine = entry.magazine.get() 
			z_offset = entry.z_offset.get()
			if cam_file:
				worksheet.write(row, col, i)
				worksheet.write(row, col + 1, get_second_last_folder(cam_file))
				worksheet.write(row, col + 2, int(magazine) if magazine else 0)
				worksheet.write(row, col + 3, int(z_offset))

			if not row % 2 == 0 and cam_file:
				worksheet.set_row(row, cell_format=workbook.add_format({'bg_color': "#B4B4B4", 'align': 'center', 'border':1}))

			row += 1

	if not top_frame.excell.winfo_ismapped():
			top_frame.excell.pack(side="right")
	try:
		workbook.close()
		if messagebox.askyesno("Ficheiro Criado", f"Ficheiro Excel 'Controlo_O{program_num}.xlsx' foi criado. Deseja abrir?"):
			os.startfile(fr'D:\RobotBM\Controlo_O{program_num}.xlsx')
	except Exception as e:
		messagebox.showerror("Erro", f"Erro ao criar ficheiro Excel: {e}")


def main():
	root = tk.Tk()
	root.title("Batista Moldes - Fanuc Post Processor")
	root.state('zoomed')
	
	# Initialize CAM file searcher
	cam_searcher = CAMFileSearcher()

	def clearall(entries):
		for p in entries:
			p.clear()
		top_frame.gerar.pack_forget()
		top_frame.clrall.pack_forget()
		top_frame.excell.pack_forget()
	
	# Main frame
	main_frame = tk.Frame(root)
	main_frame.pack(fill="both", expand=True)
	
	# Top frame
	top_frame = tk.Frame(main_frame)
	top_frame.pack(fill="x")
	
	tk.Label(top_frame, text="Programa #").pack(side="left")
	program_num = tk.Entry(top_frame, width=10)
	program_num.insert(0, "1000")
	program_num.pack(side="left")
	
	# Canvas for scrollable entries
	canvas = tk.Canvas(main_frame)
	scrollbar = tk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
	canvas.configure(yscrollcommand=scrollbar.set)
	canvas.pack(side="left", fill="both", expand=True)
	scrollbar.pack(side="right", fill="y")
	
	# Frame inside canvas
	frame = tk.Frame(canvas)
	canvas.create_window((0, 0), window=frame, anchor="nw")
	
	entries = []

	top_frame.gerar = tk.Button(top_frame, text="Gerar Programa", command=lambda: generate())
	top_frame.clrall = tk.Button(top_frame, text="Limpar Tudo", command=lambda: clearall(entries))
	top_frame.excell = tk.Button(top_frame, text="Gerar ficheiro de controlo", command=lambda: excell(entries, top_frame, program_num.get()))
	
	# Save and Load buttons
	tk.Button(top_frame, text="Guardar Programa", command=lambda: save_configuration(entries, program_num)).pack(side="right", padx=5)
	tk.Button(top_frame, text="Carregar Programa", command=lambda: load_configuration(entries, program_num, top_frame)).pack(side="right", padx=5)
	
	for i in range(1, 101):
		entry = ElectrodeEntry(frame, i, entries, top_frame, cam_searcher)
		entry.frame.pack(anchor='w', pady=2)
		entries.append(entry)

	frame.update_idletasks()
	canvas.configure(scrollregion=canvas.bbox("all"))
	
	# Mouse wheel scrolling
	def _on_mousewheel(event):
		canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
	
	canvas.bind_all("<MouseWheel>", _on_mousewheel)
	
	def on_closing():
		"""Handle window close event with autosave"""
		autosave_on_exit(entries, program_num)
		root.destroy()
	
	root.protocol("WM_DELETE_WINDOW", on_closing)
	
	def generate():
		output_path = filedialog.asksaveasfilename(
			initialfile=f"O{program_num.get()}",
			initialdir=r"D:\RobotBM",
			filetypes=[("All Files", "*.*")]
		)
		if output_path:
			generate_program(entries, program_num.get(), output_path, top_frame)
	
	root.mainloop()

if __name__ == '__main__':
	main()