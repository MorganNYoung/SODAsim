# import Tkinter and ttk:
try:
    import tkinter as tk
    from tkinter import ttk
    from tkinter import *
except ImportError:
    import Tkinter as tk
    from Tkinter import ttk
    from Tkinter import *



from math import floor, ceil, radians, cos, sin, log, exp, pi
from random import random, gauss, sample
import re, os, sys
from time import time, sleep
from hashlib import sha256
import openpyxl
from textwrap import wrap
from importlib.resources import files, as_file



class root(tk.Tk):
    def __init__(self, *args, **kwargs):
        # init function:
        tk.Tk.__init__(self, *args, **kwargs)
        
        self.geometry(str(info.width) + 'x' + str(info.height))
        self['background'] = info.back_col

        # make window non-resizable:
        self.resizable(False, False)

        # frame style:
        frame_style = ttk.Style()
        frame_style.configure('frame_style.TFrame', background = info.back_col)

        # radiobutton style:
        radiobutton_style = ttk.Style()
        radiobutton_style.configure('radiobutton_style.TRadiobutton', font = ('Helvetica 8'), background = info.back_col)
        
        # set style:
        style = ttk.Style()
        style.theme_use('alt')

        # create a container:
        container = tk.Frame(self)
        container.pack(side = 'top', fil = 'both', expand = True)
        container.grid_rowconfigure(0, weight = 1)
        container.grid_columnconfigure(0, weight = 1)

        info.container = container
        self.frames = {}
        self.frames[page] = self.make_frame(page)
        self.show_frame(page)
        
    def make_frame(self, page):
        frame = page(info.container, self)
        frame.grid(row = 0, column = 0, sticky = 'nsew')
        frame['background'] = info.back_col
        return frame
        
    def show_frame(self, cont):
        frame = self.frames[cont]
        frame.tkraise()



class info:
    # main window:
    width = 1000
    height = 600
    canvas_dim = height - 60
    entry_frame_width = width - height - 20
    min_widgets_height = None
    grid_info_width = entry_frame_width - 22
    back_col = 'steelblue'
    canvas_col = '#F0F0F0'
    label_font = ('Helvetica 8')
    button_font = ('Helvetica 8')
    numex = '(?:-?\d+\.?\d*(?:e[\-\+]\d+)?)'
    grid_mode = None

    # page instructions:
    inst_text = {
        'intro' : 'INTRO: Read the scrolling instructions to the left, select the type of simulation to run, and click the \'Next\' button.',
        'preset' : 'PRESET: Select a shape and neighbor combination from the drop-down menu, or select the \'custom\' option to create a custom shape on the following pages.',
        'shape' : 'SHAPE: Enter at least three vertices that define your shape, which must contain the origin. Choose numbers that will not lead to computational rounding error.',
        'neighbors' : 'NEIGHBORS: Add each neighbor of your shape by entering the x and y displacement of the neighbor shape center from the origin and counterclockwise rotation in degrees. Choose numbers that will not lead to computational rounding error.',
        'boundary' : 'BOUNDARIES: Add at least one boundary to enclose your set of shapes. Boundaries and shapes may share edges. Each shape in your set must be fully within a boundary and may not share any area with an inverse boundary.',
        'propagation' : 'PROPAGATION: Press the \'Propagation\' button to begin building your set of shapes. You may pause to ensure that shapes are within the desired configuration. If not, use the \'Back\' button to adjust inputs on previous pages.',
        'state' : 'STATES: Build a state diagram by adding at least one state and optionally adding state transitions and shape properties. Double-click the grid to add a state at that location, and click and drag a state to adjust its location.',
        'add_state' : 'ADD STATE: Enter the name of the new state and select a color for shapes in that state. Transition conditions will be evaluated in the order displayed on the right panel; use the arrows to change order.',
        'add_trans' : 'ADD TRANSITION: Select the initial and final states of the transition and enter an expression under which the transition occurs. The \'View functions\' button displays functions, syntax, and examples.',
        'add_property' : 'ADD SHAPE PROPERTY: Enter the name of the new property and enter a number or expression for the value of the property during all events given below. The \'View functions\' button displays functions, syntax, and examples.',
        'initial' : 'INITIAL STATES: Select a state from the drop-down menu to assign shape(s) to that state at time step 0 by using either the selectors or by clicking on shapes. All shapes must be assigned to one and only one initial state.',
        'sim' : 'SIMULATION: Use the buttons below to reset, compute, view, load, and save simulation steps.',
        'add_steps' : 'COMPUTE STEPS: Enter the number of steps to add to the existing simulation.',
        'view_sim' : 'COMPILE SIMULATION: Enter required parameters and compile simulation to view. If seconds per step is too short to allow equal time for each step, value will be adjusted.',
        'play_sim' : 'VIEW: To adjust step, either drag triangular slider or enter step number in box below slider.'
    }

    # intro:
    intro_image = 'SODAsim_INTRO_IMAGE.png'
    popup_image = 'SODAsim_LANGUAGE_IMAGE.png'
    params_file_hash = None

    # preset:
    preset = None
    x_min = -5
    x_max = 5
    y_min = -5
    y_max = 5
    xy_intv = 1
    graph_col = 'cadetblue'
    select_vertices = {
        'triangle (3 neighbors)' : [[0, 1], [-1, -1], [1, -1]],
        'square (4 neighbors)' : [[1, 1], [-1, 1], [-1, -1], [1, -1]],
        'square lattice (4 neighbors)' : [[1, 0], [0.75, 0.25], [-0.75, 0.25], [-1, 0], [-0.75, -0.25], [0.75, -0.25]],
        'pentagon (5 neighbors)' : [[1, 0], [0, 1], [-1, 0], [-1, -1], [1, -1]],
        'hexagon (6 neighbors)' : [[1, 0], [0.6, 1], [-0.6, 1], [-1, 0], [-0.6, -1], [0.6, -1]],
        'pentagon (7 neighbors)' : [[1, 0], [0, 1], [-1, 0], [-1, -1], [1, -1]],
        'square (8 neighbors)' : [[1, 1], [-1, 1], [-1, -1], [1, -1]],
        'triangle (9 neighbors)' : [[0, 1], [-1, -1], [1, -1]],
        'triangle (12 neighbors)' : [[0, 1], [-1, -1], [1, -1]],
        'triangle (15 neighbors)' : [[0, 1], [-1, -1], [1, -1]],
        'right triangle (2 neighbors)' : [[0, 0], [1, 0], [0, 1]],
        'right triangle (3 neighbors)' : [[0, 0], [1, 0], [0, 1]],
        'right triangle (4 neighbors)' : [[0, 0], [1, 0], [0, 1]],
        'hexagon (18 neighbors)' : [[1, 0], [0.6, 1], [-0.6, 1], [-1, 0], [-0.6, -1], [0.6, -1]],
        'square (24 neighbors)' : [[1, 1], [-1, 1], [-1, -1], [1, -1]],
        'custom' : []
    }
    select_neighbors = {
        'triangle (3 neighbors)': [[1, 0, 180], [-1, 0, 180], [0, -2, 180]],
        'square (4 neighbors)' : [[2, 0, 0], [0, 2, 0], [-2, 0, 0], [0, -2, 0]],
        'square lattice (4 neighbors)' : [[1, 1, 90], [-1, 1, 270], [-1, -1, 90], [1, -1, 270]],
        'pentagon (5 neighbors)' : [[2, 0, 0], [1, 1, 180], [-1, 1, 180], [-2, 0, 0], [0, -2, 180]],
        'hexagon (6 neighbors)' : [[1.6, 1, 0], [0, 2, 0], [-1.6, 1, 0], [-1.6, -1, 0], [0, -2, 0], [1.6, -1, 0]],
        'pentagon (7 neighbors)' : [[2, 0, 0], [1, 1, 180], [-1, 1, 180], [-2, 0, 0], [-2, -2, 180], [0, -2, 180], [2, -2, 180]],
        'square (8 neighbors)' : [[2, 0, 0], [2, 2, 0], [0, 2, 0], [-2, 2, 0], [-2, 0, 0], [-2, -2, 0], [0, -2, 0], [2, -2, 0]],
        'triangle (9 neighbors)' : [[1, 0, 180], [-1, 0, 180], [0, -2, 180], [2, 0, 0], [1, 2, 0], [-1, 2, 0], [-2, 0, 0], [-1, -2, 0], [1, -2, 0]],
        'triangle (12 neighbors)' : [[1, 0, 180], [-1, 0, 180], [0, -2, 180], [2, 0, 0], [1, 2, 0], [0, 2, 180],
                                     [-1, 2, 0], [-2, 0, 0], [-2, -2, 180], [-1, -2, 0], [1, -2, 0], [2, -2, 180]],
        'triangle (15 neighbors)' : [[1, 0, 180], [-1, 0, 180], [0, -2, 180], [2, 0, 0], [1, 2, 0], [0, 2, 180],
                                     [-1, 2, 0], [-2, 0, 0], [-2, -2, 180], [-1, -2, 0], [1, -2, 0], [2, -2, 180],
                                     [0, 4, 0], [-3, -2, 0], [3, -2, 0]],
        'right triangle (2 neighbors)' : [[1, 1, 180], [0, 0, 90]],
        'right triangle (3 neighbors)' : [[1, 1, 180], [0, 0, 90], [0, 0, 270]],
        'right triangle (4 neighbors)' : [[1, 1, 180], [0, 0, 90], [0, 0, 270], [0, 0, 180]],
        'hexagon (18 neighbors)' : [[1.6, 1, 0], [0, 2, 0], [-1.6, 1, 0], [-1.6, -1, 0], [0, -2, 0], [1.6, -1, 0],
                                    [3.2, 0, 0], [3.2, 2, 0], [1.6, 3, 0], [0, 4, 0], [-1.6, 3, 0], [-3.2, 2, 0],
                                    [-3.2, 0, 0], [-3.2, -2, 0], [-1.6, -3, 0], [0, -4, 0], [1.6, -3, 0], [3.2, -2, 0]],
        'square (24 neighbors)' : [[2, 0, 0], [2, 2, 0], [0, 2, 0], [-2, 2, 0], [-2, 0, 0], [-2, -2, 0], [0, -2, 0], [2, -2, 0],
                                   [4, 0, 0], [4, 2, 0], [4, 4, 0], [2, 4, 0], [0, 4, 0], [-2, 4, 0], [-4, 4, 0], [-4, 2, 0],
                                   [-4, 0, 0], [-4, -2, 0], [-4, -4, 0], [-2, -4, 0], [0, -4, 0], [2, -4, 0], [4, -4, 0], [4, -2, 0]],
        'custom' : []
    }

    # shape:
    vertices = []

    # neighbors:
    neighbors = []
    neighbors_xy = []

    # boundary:
    boundary_info_canvas_height = 135
    boundary_pts = []
    boundary = []
    inverse_boundary = []
    inverse_bound_col = 'purple'

    # propagation:
    prop_status = 'paused'
    prop_cell = 0
    shapes_list = []
    shape_IDs = {}
    neighbors_list = []
    rotation_centers = []
    rotation_vertices = []
    num_cells = 0

    # state:
    states = {' ' : None}
    states_list = []
    state_coords = {}
    max_state_name_chars = 20
    adjust_state = None
    adjust_state_xy = None
    curr_state_coords = None
    trans = {}
    trans_props = {}
    props_list = []
    init_props = {}
    delta_props = {}
    incomplete_props = []
    reserved_keywords = [
        'STEP', 'states', 'self', 'None', 'index', 'timestep', 'numshapes', 'True', 'False', 'def', 'idx', 'nidx',
        'floor', 'ceil', 'abs', 'mod', 'sin', 'cos', 'ln', 'log', 'exp', 'round',
        'min', 'max', 'mean', 'unifrand', 'gaussrand', 'prob',
        'not', 'xpos', 'ypos', 'exists', 'instate', 'val', 
        'ncount', 'nrand', 'nsamp', 'nmin', 'nmax', 'nmean', 'nsum', 
        'tcount', 'trand', 'tsamp', 'tmin', 'tmax', 'tmean', 'tsum'
    ]
    function_names = [
        'floor', 'ceil', 'abs', 'mod', 'sin', 'cos', 'ln', 'log', 'exp', 'round',
        'min', 'max', 'mean', 'unifrand', 'gaussrand', 'prob',
        'not', 'xpos', 'ypos', 'exists', 'instate', 'val', 
        'ncount', 'nrand', 'nsamp', 'nmin', 'nmax', 'nmean', 'nsum', 
        'tcount', 'trand', 'tsamp', 'tmin', 'tmax', 'tmean', 'tsum'
    ]
    noise_function_names = [
        'unifrand', 'gaussrand', 'prob', 'nrand', 'nsamp', 'trand', 'tsamp'
    ]
    colors = [
        'red', 'darkred', 'crimson',
        'orange', 'darkorange', 'orangered',
        'yellow', 'gold', 'goldenrod',
        'greenyellow', 'green', 'darkgreen',
        'blue', 'lightskyblue', 'aqua',
        'purple', 'indigo', 'orchid',
        'hotpink', 'chocolate', 'gray', 'white', 'black'
    ]

    # add_state:
    edit_state = ''

    # add_trans:
    edit_trans = ''

    # add_property:
    edit_prop = ''

    # initial:
    initial_states = {}
    remaining_cells = 0
    orig_initial_states = {}

    # sim:
    sim_status_canvas_width = entry_frame_width - 50
    sim_status_canvas_height = 80
    indicator_dims = [10, sim_status_canvas_width-10]
    cell_info_canvas_height = 100
    sim_status = 'paused'
    timestep = 0
    prev_states = {}
    prev_props = {}
    fixed_step_vals = {}
    step_states = {}
    step_props = {}
    sim_data = {}
    sim_colors = {}
    visible_shapes = []
    state_counts = {}
    prop_means = {}
    step_info = {}
    step_move = 0
    ind_x = None

    # add_steps:
    sim_cleared = False
    max_timestep = 0

    # view_sim:
    time_incr = None
    color_schemes = ['rainbow', 'pastel rainbow', 'blue → red', 'grayscale']
    view_category = None
    color_scheme = None
    min_prop = None
    max_prop = None
    prop_range = [None, None]
    view_cell = None

    # summary:
    summary_width = 1000
    summary_height = 600
    summary_labels_dim = 75
    summary_graph_width = summary_width - summary_labels_dim - 62
    summary_graph_height = summary_height - summary_labels_dim - 308
    point_canvas_width = 200
    point_canvas_height = 105
    summary_axes = {
        'set' : False,
        'x' : {'min' : None, 'max' : None, 'incr' : None, 'scale' : None},
        'y' : {'min' : None, 'max' : None, 'incr' : None, 'scale' : None}
    }

    # load/save params/file:
    save_sim_width = 343
    save_sim_height = 230
    popup_content = []
    example_sims = {
        'Conway\'s Game of Life' : 'SODAsim_CONWAYS_GAME_OF_LIFE.txt',
        'basic contagious illness' : 'SODAsim_BASIC_CONTAGIOUS_ILLNESS.txt',
        'contagious illness: mutations' : 'SODAsim_CONTAGIOUS_ILLNESS_MUTATIONS.txt',
        'contagious illness: subpopulations' : 'SODAsim_CONTAGIOUS_ILLNESS_SUBPOPULATIONS.txt',
        'contagious illness: extended neighborhood' : 'SODAsim_CONTAGIOUS_ILLNESS_EXTENDED_NEIGHBORHOOD.txt',
        'contagious illness: vaccination & immunity' : 'SODAsim_CONTAGIOUS_ILLNESS_IMPERFECT_IMMUNITY.txt',
        '3D diffusion' : 'SODAsim_3D_DIFFUSION.txt',
        'random walk' : 'SODAsim_RANDOM_WALK.txt',
        'pathfinder' : 'SODAsim_PATHFINDER.txt',
        'patterning' : 'SODAsim_PATTERNING.txt',
        'grazing' : 'SODAsim_GRAZING.txt',
        'roots' : 'SODAsim_ROOTS.txt',
        'Plinko' : 'SODAsim_PLINKO.txt'
    }
    step_lines = {}



class page(tk.Frame):
    def __init__(self, parent, controller):
        tk.Frame.__init__(self, parent)
        controller.title('SODAsim (Step-by-step Operating Discrete Automaton Simulator)')
        self.controller = controller



        # MAIN PAGE WIDGETS:

        # canvas_frame:
        self.canvas_frame = tk.Frame(self, background = info.back_col, name = 'canvas_frame')
        self.canvas_frame.grid(row = 0, column = 0, rowspan = 4, padx = (20,0), pady = (20,0), sticky = 'nw')

        # instructions frame:
        self.inst_frame = tk.Frame(self, background = info.back_col, name = 'inst_frame', borderwidth = 0)
        self.inst_frame.grid(row = 0, column = 1, columnspan = 2, padx = (20,20), pady = (20,0), sticky = 'nw')
        
        # instructions:
        self.instructions = ttk.Label(
            self.inst_frame,
            text = '',
            font = info.label_font,
            background = info.back_col,
            wraplength = info.entry_frame_width
        )
        self.instructions.grid(row = 0, column = 0, sticky = 'nw')

        # entry_frame:
        self.entry_frame = tk.Frame(self, background = info.back_col, name = 'entry_frame')
        self.entry_frame.grid(row = 1, column = 1, columnspan = 2, padx = (20,20), pady = (10,0), sticky = 'nw')

        # note_frame:
        self.note_frame = tk.Frame(self, background = info.back_col, name = 'note_frame')
        self.note_frame.grid(row = 2, column = 1, columnspan = 2, padx = (20,20), pady = (10,10), sticky = 'nw')
        
        # note:
        self.note = ttk.Label(
            self.note_frame,
            text = '',
            font = info.label_font,
            foreground = 'red',
            background = info.back_col,
            wraplength = info.entry_frame_width,
            anchor = 'nw'
        )
        self.note.grid(row = 0, column = 0, sticky = 'sew')

        # back button:
        self.back_button = tk.Button(
            self,
            text = '< Back',
            width = 10,
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.back,
            name = 'back_button'
        )
        self.back_button.grid(row = 3, column = 1, padx = (20,0), sticky = 'sw')

        # next button:
        self.next_button = tk.Button(
            self,
            text = 'Next >',
            width = 10,
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.next,
            name = 'next_button'
        )
        self.next_button.grid(row = 3, column = 2, padx = (0,20), sticky = 'se')
        

        
        # CANVAS_FRAME WIDGETS:

        # frame for intro_canvas and scrollbar:
        self.intro_canvas_frame = tk.Frame(self.canvas_frame, background = info.back_col, name = 'intro_canvas_frame')
        self.intro_canvas_frame.grid(row = 0, column = 0, sticky = 'nw')

        # scrollbar for intro_canvas:
        intro_scroll = tk.Scrollbar(self.intro_canvas_frame, orient = 'vertical')
        intro_scroll.grid(row = 0, column = 1, padx = (5,0), sticky = 'ns')
        # intro_canvas:
        self.intro_canvas = tk.Canvas(
            self.intro_canvas_frame,
            width = info.canvas_dim - 2,
            height = info.canvas_dim + 20,
            background = 'white',
            yscrollcommand = intro_scroll.set,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.intro_canvas.grid(row = 0, column = 0, sticky = 'nw')
        self.intro_canvas.bind('<MouseWheel>', self.scroll_intro)
        intro_scroll.config(command = self.intro_canvas.yview)

        # canvas:
        self.canvas = tk.Canvas(
            self.canvas_frame,
            width = info.canvas_dim + 20,
            height = info.canvas_dim + 20,
            background = info.canvas_col,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.canvas.grid(row = 1, column = 0, sticky = 'nw')
        self.canvas.grid_remove()

        # state_canvas:
        self.state_canvas = tk.Canvas(
            self.canvas_frame,
            width = info.canvas_dim + 20,
            height = info.canvas_dim + 20,
            background = info.canvas_col,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.state_canvas.grid(row = 2, column = 0, sticky = 'nw')
        self.state_canvas.bind('<Double-Button-1>', self.add_state)
        self.state_canvas.grid_remove()

        # sim_canvas:
        self.sim_canvas = tk.Canvas(
            self.canvas_frame,
            width = info.canvas_dim + 20,
            height = info.canvas_dim + 20,
            background = info.canvas_col,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.sim_canvas.grid(row = 3, column = 0, sticky = 'nw')
        self.sim_canvas.grid_remove()



        # ENTRY_FRAME SUBFRAMES:

        # intro_frame:
        self.intro_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'intro_frame')
        self.intro_frame.grid(row = 0, column = 0, columnspan = 2, sticky = 'new')

        # shape_menu_frame:
        self.shape_menu_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'shape_menu_frame')
        self.shape_menu_frame.grid(row = 1, column = 0, columnspan = 2, sticky = 'new')
        self.shape_menu_frame.grid_columnconfigure(0, weight = 1)
        
        # coords_frame:
        self.coords_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'coords_frame')
        self.coords_frame.grid(row = 2, column = 0, columnspan = 2, sticky = 'new')
        
        # propagation_frame:
        self.propagation_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'propagation_frame')
        self.propagation_frame.grid(row = 3, column = 0, columnspan = 2, sticky = 'new')
        for col in [0, 1]:
            self.propagation_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')
        
        # diagram_add_frame:
        self.diagram_add_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'diagram_add_frame')
        self.diagram_add_frame.grid(row = 4, column = 0, columnspan = 2, sticky = 'new')
        for col in [0, 1, 2]:
            self.diagram_add_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')
            
        # name_frame:
        self.name_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'name_frame')
        self.name_frame.grid(row = 5, column = 0, columnspan = 2, sticky = 'new')

        # color_frame:
        self.color_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'color_frame')
        self.color_frame.grid(row = 6, column = 0, columnspan = 2, sticky = 'new')
        for col in [0, 1]:
            self.color_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')

        # trans_frame:
        self.trans_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'trans_frame')
        self.trans_frame.grid(row = 7, column = 0, columnspan = 2, sticky = 'new')
        for col in [0]:
            self.trans_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')

        # initial_frame:
        self.initial_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'initial_frame')
        self.initial_frame.grid(row = 8, column = 0, columnspan = 2, sticky = 'new')
        for col in [0, 1]:
            self.initial_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')

        # sim_buttons_frame:
        self.sim_buttons_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'sim_buttons_frame')
        self.sim_buttons_frame.grid(row = 9, column = 0, columnspan = 2, sticky = 'new')
        for col in [0, 1, 2]:
            self.sim_buttons_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')

        # compute_steps_frame:
        self.compute_steps_frame = tk.LabelFrame(self.entry_frame, text = 'Compute steps', font = info.label_font, borderwidth = 5, padx = 20, pady = 20, background = info.back_col, name = 'compute_steps_frame')
        self.compute_steps_frame.grid(row = 10, column = 0, columnspan = 2, pady = (20,0), sticky = 'new')

        # view_sim_frame:
        self.view_sim_frame = tk.LabelFrame(self.entry_frame, text = 'Viewing parameters', font = info.label_font, borderwidth = 5, padx = 20, pady = 20, background = info.back_col, name = 'view_sim_frame')
        self.view_sim_frame.grid(row = 11, column = 0, columnspan = 2, pady = (20,0), sticky = 'new')
        self.view_sim_frame.grid_rowconfigure(2, weight = 1)
        for col in [0, 1]:
            self.view_sim_frame.grid_columnconfigure(col, weight = 1)

        # sim_status_frame:
        self.sim_status_frame = tk.LabelFrame(self.entry_frame, text = 'View simulation', font = info.label_font, borderwidth = 5, padx = 20, pady = 20, background = info.back_col, name = 'sim_status_frame')
        self.sim_status_frame.grid(row = 12, column = 0, columnspan = 2, pady = (20,0), sticky = 'new')
        for col in [0, 1, 2]:
            self.sim_status_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')

        # grid_frame:
        self.grid_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'grid_frame')
        self.grid_frame.grid(row = 13, column = 0, columnspan = 2, pady = (20,0), sticky = 'new')

        # diagram_buttons_frame:
        self.diagram_buttons_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'diagram_buttons_frame')
        self.diagram_buttons_frame.grid(row = 14, column = 0, columnspan = 2, pady = (20,0), sticky = 'new')
        for col in [0, 1, 2]:
            self.diagram_buttons_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')

        # boundary_frame:
        self.boundary_frame = tk.Frame(self.entry_frame, background = info.back_col, name = 'boundary_frame')
        self.boundary_frame.grid(row = 15, column = 0, columnspan = 2, pady = (20,0), sticky = 'new')
        for col in [0, 1]:
            self.boundary_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')



        # INTRO_FRAME WIDGETS:
        
        # radiobutton control variable:
        info.intro_choice = StringVar()
        
        # radiobutton choice for new simulation:
        new_sim = tk.Radiobutton(
            self.intro_frame,
            text = 'New simulation',
            font = info.label_font,
            variable = info.intro_choice,
            value = 'new',
            background = info.back_col,
            activebackground = info.back_col,
            command = self.set_intro_mode)
        new_sim.grid(row = 0, column = 0, sticky = 'w')

        # radiobutton choice for example simulation:
        example_sim = tk.Radiobutton(
            self.intro_frame,
            text = 'Example simulation',
            font = info.label_font,
            variable = info.intro_choice,
            value = 'example',
            background = info.back_col,
            activebackground = info.back_col,
            command = lambda : self.set_intro_mode())
        example_sim.grid(row = 1, column = 0, sticky = 'w')

        # radiobutton choice for saved simulation:
        saved_sim = tk.Radiobutton(
            self.intro_frame,
            text = 'Saved simulation',
            font = info.label_font,
            variable = info.intro_choice,
            value = 'saved',
            background = info.back_col,
            activebackground = info.back_col,
            command = lambda : self.set_intro_mode())
        saved_sim.grid(row = 2, column = 0, sticky = 'w')




        # SHAPE_MENU WIDGETS:
        
        # option menu for type of shape:
        self.preset = StringVar()
        self.preset.set('Select a shape')
        self.shape_menu = tk.OptionMenu(
            self.shape_menu_frame,
            self.preset,
            *[s for s in info.select_vertices],
            command = lambda _ : self.draw_canvas(self.canvas)
        )
        self.shape_menu.config(font = info.label_font)
        self.nametowidget(self.shape_menu.menuname).config(font = info.label_font)
        self.shape_menu.grid(row = 0, column = 0, sticky = 'new')



        # COORDS_FRAME WIDGETS:

        # x label:
        self.x_label = ttk.Label(
            self.coords_frame,
            text = 'x: ',
            font = info.label_font,
            background = info.back_col
        )
        self.x_label.grid(row = 0, column = 0, sticky = 'w')
        
        # x entry:
        self.x_entry = ttk.Entry(self.coords_frame, textvariable = '', width = 20)
        self.x_entry.grid(row = 0, column = 1, sticky = 'w')

        # y label:
        self.y_label = ttk.Label(
            self.coords_frame,
            text = 'y: ',
            font = info.label_font,
            background = info.back_col
        )
        self.y_label.grid(row = 1, column = 0, sticky = 'w')
        
        # y entry:
        self.y_entry = ttk.Entry(self.coords_frame, textvariable = '', width = 20)
        self.y_entry.grid(row = 1, column = 1, sticky = 'w')
        
        # theta label:
        self.theta_label = ttk.Label(
            self.coords_frame,
            text = 'ϴ: ',
            font = info.label_font,
            background = info.back_col
        )
        self.theta_label.grid(row = 2, column = 0, sticky = 'w')
        
        # theta entry:
        self.theta_entry = ttk.Entry(self.coords_frame, textvariable = '', width = 20)
        self.theta_entry.grid(row = 2, column = 1, sticky = 'w')

        # button to add point:
        self.add_button = tk.Button(
            self.coords_frame,
            text = 'Add',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.adj_add
        )
        self.add_button.grid(row = 3, column = 0, columnspan = 2, pady = (5,0), sticky = 'ew')



        # PROPAGATION_FRAME WIDGETS:

        # button to trigger propagation:
        self.prop_button = tk.Button(
            self.propagation_frame,
            text = 'Propagate',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.propagate
        )
        self.prop_button.grid(row = 0, column = 0, padx = (0,10), sticky = 'ew')

        # button to pause propagation:
        self.pause_prop_button = tk.Button(
            self.propagation_frame,
            text = 'Pause',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.pause_propagation
        )
        self.pause_prop_button.grid(row = 0, column = 1, padx = (10,0), sticky = 'ew')

        # total cells label:
        self.total_cells_label = ttk.Label(
            self.propagation_frame,
            text = 'Total shapes: 0',
            font = info.label_font,
            background = info.back_col,
        )
        self.total_cells_label.grid(row = 1, column = 0, columnspan = 2, pady = (20,0), sticky = 'w')



        # DIAGRAM_ADD_FRAME WIDGETS:
        
        # button to add transition between states:
        add_trans_button = tk.Button(
            self.diagram_add_frame,
            text = 'Add transition',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.add_trans
        )
        add_trans_button.grid(row = 0, column = 0, padx = (0,14), sticky = 'ew')

        # button to add cell property:
        add_prop_button = tk.Button(
            self.diagram_add_frame,
            text = 'Add property',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.add_prop
        )
        add_prop_button.grid(row = 0, column = 1, padx = (6,6), sticky = 'ew')

        # button to view functions:
        view_fxs_button = tk.Button(
            self.diagram_add_frame,
            text = 'View functions',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.view_fxs
        )
        view_fxs_button.grid(row = 0, column = 2, padx = (14,0), sticky = 'ew')



        # NAME_FRAME WIDGETS:

        # name label:
        self.name_label = ttk.Label(
            self.name_frame,
            text = 'Name: ',
            font = info.label_font,
            background = info.back_col
        )
        self.name_label.grid(row = 0, column = 0, sticky = 'w')
        
        # name entry:
        self.name_entry = ttk.Entry(self.name_frame, textvariable = '', width = 20)
        self.name_entry.grid(row = 0, column = 1, sticky = 'w')



        # COLOR_FRAME WIDGETS:

        # option menu for selecting color of state:
        self.state_color = StringVar()
        self.state_color.set('Select a color')
        self.color_menu = tk.OptionMenu(
            self.color_frame,
            self.state_color,
            *[c for c in info.colors]
        )
        self.color_menu.config(font = info.label_font)
        self.nametowidget(self.color_menu.menuname).config(font = info.label_font)
        self.color_menu.grid(row = 0, column = 0, pady = (5,0), sticky = 'new')


        
        # TRANS_FRAME WIDGETS:

        # option menu for selecting initial state of transition:
        self.init_state = StringVar()
        self.init_state.set('Select an initial state')
        self.init_menu = tk.OptionMenu(
            self.trans_frame,
            self.init_state,
            *[s for s in info.states]
        )
        self.init_menu.config(font = info.label_font)
        self.nametowidget(self.init_menu.menuname).config(font = info.label_font)
        self.init_menu.grid(row = 0, column = 0, sticky = 'new')

        # option menu for selecting final state of transition:
        self.final_state = StringVar()
        self.final_state.set('Select a final state')
        self.final_menu = tk.OptionMenu(
            self.trans_frame,
            self.final_state,
            *[s for s in info.states]
        )
        self.final_menu.config(font = info.label_font)
        self.nametowidget(self.final_menu.menuname).config(font = info.label_font)
        self.final_menu.grid(row = 1, column = 0, pady = (5,0), sticky = 'new')

        # expression label:
        self.expr_label = ttk.Label(
            self.trans_frame,
            text = 'Expression: ',
            font = info.label_font,
            background = info.back_col
        )
        self.expr_label.grid(row = 2, column = 0, pady = (20,0), sticky = 'w')
        
        # expression entry:
        self.expr_entry = ttk.Entry(self.trans_frame, textvariable = '')
        self.expr_entry.grid(row = 3, column = 0, sticky = 'ew')

        
        
        # INITIAL_FRAME WIDGETS:

        # option menu for selection of initial state:
        self.state_select = StringVar()
        self.state_select.set('Select a state')
        self.state_menu = tk.OptionMenu(
            self.initial_frame,
            self.state_select,
            *[s for s in info.states]
        )
        self.state_menu.config(font = info.label_font)
        self.nametowidget(self.state_menu.menuname).config(font = info.label_font)
        self.state_menu.grid(row = 0, column = 0, columnspan = 2, pady = (0,20), sticky = 'new')

        # radiobutton control variable:
        self.choice = StringVar()
        
        # radiobutton choice for selecting all remaining cells:
        self.all_cells = tk.Radiobutton(
            self.initial_frame,
            text = 'All remaining shapes',
            font = info.label_font,
            variable = self.choice,
            value = 'all',
            background = info.back_col,
            activebackground = info.back_col,
            command = self.select_all_cells)
        self.all_cells.grid(row = 1, column = 0, columnspan = 2, sticky = 'w')

        # radiobutton choice for deselecting all selected cells:
        self.no_cells = tk.Radiobutton(
            self.initial_frame,
            text = 'No shapes',
            font = info.label_font,
            variable = self.choice,
            value = 'none',
            background = info.back_col,
            activebackground = info.back_col,
            command = self.select_no_cells)
        self.no_cells.grid(row = 2, column = 0, columnspan = 2, sticky = 'w')

        # radiobutton choice for selecting all cells with all neighbors:
        self.all_neighbors_cells = tk.Radiobutton(
            self.initial_frame,
            text = 'Shapes with complete set of neighbors',
            font = info.label_font,
            variable = self.choice,
            value = 'not_missing',
            background = info.back_col,
            activebackground = info.back_col,
            command = self.select_cells_with_all_neighbors)
        self.all_neighbors_cells.grid(row = 3, column = 0, columnspan = 2, sticky = 'w')

        # radiobutton choice for selecting all cells missing neighbors:
        self.missing_neighbors_cells = tk.Radiobutton(
            self.initial_frame,
            text = 'Shapes missing neighbors',
            font = info.label_font,
            variable = self.choice,
            value = 'missing',
            background = info.back_col,
            activebackground = info.back_col,
            command = self.select_cells_missing_neighbors)
        self.missing_neighbors_cells.grid(row = 4, column = 0, columnspan = 2, sticky = 'w')

        # random_frame:
        self.random_frame = tk.Frame(self.initial_frame, background = info.back_col, name = 'random_frame')
        self.random_frame.grid(row = 5, column = 0, columnspan = 2, sticky = 'new')

        # radiobutton choice for selecting a number of random cells given by random_entry:
        self.random_cells = tk.Radiobutton(
            self.random_frame,
            text = 'Randomly chosen shapes (enter number): ',
            font = info.label_font,
            variable = self.choice,
            value = 'random',
            background = info.back_col,
            activebackground = info.back_col,
            command = self.select_random_cells)
        self.random_cells.grid(row = 0, column = 0, sticky = 'w')

        # number of random cells entry:
        self.random_entry = ttk.Entry(self.random_frame, textvariable = '', width = 10)
        self.random_entry.grid(row = 0, column = 1, sticky = 'w')

        # frame to hold 'Clear initial states' and 'Save parameters' buttons:
        initial_buttons_frame = tk.Frame(self.initial_frame, background = info.back_col, name = 'initial_buttons_frame')
        initial_buttons_frame.grid(row = 6, column = 0, columnspan = 2, pady = (20,0), sticky = 'new')
        for col in [0, 1]:
            initial_buttons_frame.grid_columnconfigure(col, weight = 1, uniform = 'yes')

        # button to clear initial states:
        self.clear_initial_button = tk.Button(
            initial_buttons_frame,
            text = 'Clear initial states',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.clear_initial
        )
        self.clear_initial_button.grid(row = 0, column = 0, padx = (0,10), sticky = 'ew')

        # button to save simulation:
        self.save_sim_button = tk.Button(
            initial_buttons_frame,
            text = 'Save parameters',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.save_params
        )
        self.save_sim_button.grid(row = 0, column = 1, padx = (10,0), sticky = 'ew')


        
        # SIM_BUTTONS_FRAME:

        # button to trigger a new simulation from initial states:
        self.new_sim_button = tk.Button(
            self.sim_buttons_frame,
            text = 'New simulation',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.new_sim
        )
        self.new_sim_button.grid(row = 0, column = 0, padx = (0, 13), sticky = 'ew')

        # button to add steps to simulation:
        self.compute_steps_button = tk.Button(
            self.sim_buttons_frame,
            text = 'Compute steps',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.add_steps
        )
        self.compute_steps_button.grid(row = 0, column = 1, padx = (7, 7), sticky = 'ew')

        # button to view simulation:
        self.view_sim_button = tk.Button(
            self.sim_buttons_frame,
            text = 'View simulation',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.view_sim
        )
        self.view_sim_button.grid(row = 0, column = 2, padx = (13, 0), sticky = 'ew')

        # button to save simulation:
        self.save_steps_button = tk.Button(
            self.sim_buttons_frame,
            text = 'Save steps',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.save_steps
        )
        self.save_steps_button.grid(row = 1, column = 0, padx = (0, 13), pady = (5, 0), sticky = 'ew')

        # button to load simulation:
        self.load_steps_button = tk.Button(
            self.sim_buttons_frame,
            text = 'Load steps',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.load_steps
        )
        self.load_steps_button.grid(row = 1, column = 1, padx = (7, 7), pady = (5, 0), sticky = 'ew')

        # button to export simulation steps data to spreadsheet:
        self.spreadsheet_button = tk.Button(
            self.sim_buttons_frame,
            text = 'Spreadsheet',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.make_spreadsheet
        )
        self.spreadsheet_button.grid(row = 1, column = 2, padx = (13, 0), pady = (5, 0), sticky = 'ew')


        
        # COMPUTE_STEPS_FRAME:

        # number of steps in simulation label:
        self.num_steps_label = ttk.Label(
            self.compute_steps_frame,
            text = 'Time steps currently in simulation: 0',
            font = info.label_font,
            background = info.back_col
        )
        self.num_steps_label.grid(row = 0, column = 0, columnspan = 2, pady = (0, 5), sticky = 'w')

        # number of additional time steps to compute label:
        self.compute_steps_label = ttk.Label(
            self.compute_steps_frame,
            text = 'Additional time steps to add: ',
            font = info.label_font,
            background = info.back_col
        )
        self.compute_steps_label.grid(row = 1, column = 0, sticky = 'w')
        
        # number of additional time steps to compute entry:
        self.compute_steps_entry = ttk.Entry(self.compute_steps_frame, textvariable = '', width = 10)
        self.compute_steps_entry.grid(row = 1, column = 1, sticky = 'w')

        # button to compute additional time steps:
        self.compute_button = tk.Button(
            self.compute_steps_frame,
            text = 'Compute',
            font = info.button_font,
            highlightbackground = info.back_col,
            width = info.OM_width-2,
            command = self.compute_steps
        )
        self.compute_button.grid(row = 2, column = 0, columnspan = 2, pady = (20,0), sticky = 'sew')

        
        
        # VIEW_SIM_FRAME:

        # incr_frame:
        self.incr_frame = tk.Frame(self.view_sim_frame, background = info.back_col, name = 'incr_frame')
        self.incr_frame.grid(row = 0, column = 0, sticky = 'new')
        
        # time per step label:
        self.incr_label = ttk.Label(
            self.incr_frame,
            text = 'Seconds per step: ',
            font = info.label_font,
            background = info.back_col
        )
        self.incr_label.grid(row = 0, column = 0, sticky = 'w')
        
        # time per step entry:
        self.incr_entry = ttk.Entry(self.incr_frame, textvariable = '', width = 10)
        self.incr_entry.grid(row = 0, column = 1, sticky = 'w')

        # option menu for what to view:
        self.view_category = StringVar()
        self.view_category.set('Select view')
        self.view_category.trace('w', self.choose_color_scheme)
        self.view_menu = tk.OptionMenu(
            self.view_sim_frame,
            self.view_category,
            ['states']
        )
        self.view_menu.config(font = info.label_font)
        self.nametowidget(self.view_menu.menuname).config(font = info.label_font)
        self.view_menu.grid(row = 1, column = 0, pady = (20,0), sticky = 'ew')

        # sim_prop_frame:
        self.sim_prop_frame = tk.LabelFrame(self.view_sim_frame, text = 'Property value display', font = info.label_font, borderwidth = 5, padx = 20, pady = 10, background = info.back_col)
        self.sim_prop_frame.grid(row = 2, column = 0, pady = (20,0), sticky = 'new')
        for col in [0, 1]:
            self.sim_prop_frame.grid_columnconfigure(0, weight = 1)

        # option menu for color_scheme:
        self.color_scheme = StringVar()
        self.color_scheme.set('Select color scheme')
        self.color_scheme_menu = tk.OptionMenu(
            self.sim_prop_frame,
            self.color_scheme,
            *[k for k in info.color_schemes]
        )
        self.color_scheme_menu.config(font = info.label_font)
        self.nametowidget(self.color_scheme_menu.menuname).config(font = info.label_font)
        self.color_scheme_menu.grid(row = 0, column = 0, columnspan = 2, pady = (5,0), sticky = 'ew')

        # value range frame:
        self.value_range_frame = tk.Frame(self.sim_prop_frame, background = info.back_col, name = 'value_range_frame')
        self.value_range_frame.grid(row = 1, column = 0, pady = (5,0), sticky = 'new')

        # value range label:
        self.val_range_label = ttk.Label(
            self.value_range_frame,
            text = 'Range (optional): ',
            font = info.label_font,
            background = info.back_col
        )
        self.val_range_label.grid(row = 0, column = 0, sticky = 'w')

        # min_prop entry:
        self.min_prop_entry = ttk.Entry(self.value_range_frame, textvariable = '', width = 10)
        self.min_prop_entry.grid(row = 0, column = 1, sticky = 'w')

        # colon label:
        self.colon_label = ttk.Label(
            self.value_range_frame,
            text = ' : ',
            font = info.label_font,
            background = info.back_col
        )
        self.colon_label.grid(row = 0, column = 2, sticky = 'w')

        # max_prop entry:
        self.max_prop_entry = ttk.Entry(self.value_range_frame, textvariable = '', width = 10)
        self.max_prop_entry.grid(row = 0, column = 3, sticky = 'w')

        # button to compile simulation data:
        self.compile_sim_button = tk.Button(
            self.view_sim_frame,
            text = 'Compile simulation data',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.compile_sim
        )
        self.compile_sim_button.grid(row = 3, column = 0, pady = (20,0), sticky = 'sew')

        # configure subframe to correct width:
        self.update()
        self.incr_frame.config(width = info.entry_frame_width-60, height = self.incr_frame.winfo_height())
        self.incr_frame.grid_propagate(0)
        self.sim_prop_frame.config(width = info.entry_frame_width-60, height = self.sim_prop_frame.winfo_height())
        self.sim_prop_frame.grid_propagate(0)
        

        
        # SIM_STATUS_FRAME:

        # button to view simulation summary:
        self.summary_button = tk.Button(
            self.sim_status_frame,
            text = 'View simulation summary',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.view_summary
        )
        self.summary_button.grid(row = 0, column = 0, columnspan = 3, pady = (0,20), sticky = 'ew')

        # button to play simulation:
        self.play_sim_button = tk.Button(
            self.sim_status_frame,
            text = 'Play',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.play_sim
        )
        self.play_sim_button.grid(row = 1, column = 0, padx = (0,13), sticky = 'ew')

        # button to pause simulation:
        self.pause_sim_button = tk.Button(
            self.sim_status_frame,
            text = 'Pause',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.pause_sim
        )
        self.pause_sim_button.grid(row = 1, column = 1, padx = (7,7), sticky = 'ew')

        # button to change parameters of simulation:
        self.change_param_button = tk.Button(
            self.sim_status_frame,
            text = 'Cancel',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.must_recompile
        )
        self.change_param_button.grid(row = 1, column = 2, padx = (13,0), sticky = 'ew')

        # simulation status canvas:
        self.sim_status_canvas = tk.Canvas(
            self.sim_status_frame,
            width = info.sim_status_canvas_width,
            height = info.sim_status_canvas_height,
            background = info.back_col,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.sim_status_canvas.grid(row = 2, column = 0, columnspan = 3, pady = (5,0), sticky = 'nw')

        # sim_status_canvas objects:
        # progression line:
        self.step_line = self.sim_status_canvas.create_line(info.indicator_dims[0], 40, info.indicator_dims[1], 40, width = 3)
        # current step triangle:
        self.step_indicator = self.sim_status_canvas.create_polygon(
            *[[info.indicator_dims[0], 40], [info.indicator_dims[0]-10, 25], [info.indicator_dims[0]+10, 25]],
            fill = 'black',
            activefill = 'red')
        self.sim_status_canvas.tag_bind(self.step_indicator, '<Button-1>', self.click_adjust_timestep)
        # labels for minimum and maximum time steps:
        self.first_step = self.sim_status_canvas.create_text(info.indicator_dims[0], 45, text = '0', anchor = 'nw')
        self.last_step = self.sim_status_canvas.create_text(info.indicator_dims[1], 45, text = '0', anchor = 'ne')
        # entry with current timestep:
        self.step_entry = ttk.Entry(self.sim_status_canvas, textvariable = StringVar(), justify = 'center', width = 10)
        self.step_entry.insert(0, '0')
        self.sim_status_canvas.create_window(info.indicator_dims[0]+(info.indicator_dims[1]-info.indicator_dims[0])/2, 55, window = self.step_entry, anchor = 'center')
        self.step_entry.bind('<Return>', self.enter_adjust_timestep)
        self.step_entry.bind('<Leave>', self.enter_adjust_timestep)

        # cell_frame:
        self.cell_frame = tk.Frame(self.sim_status_frame, background = info.back_col, name = 'cell_frame')
        self.cell_frame.grid(row = 3, column = 0, columnspan = 3, pady = (5,0), sticky = 'new')

        # cell_frame widgets:
        # scrollbar for cell_info:
        self.cell_scroll = tk.Scrollbar(self.cell_frame, orient = 'vertical')
        self.cell_scroll.grid(row = 0, column = 1, padx = (5,0), sticky = 'ns')
        # cell_info:
        self.cell_info = tk.Canvas(
            self.cell_frame,
            width = info.sim_status_canvas_width - 25,
            height = info.cell_info_canvas_height,
            background = info.canvas_col,
            yscrollcommand = self.cell_scroll.set,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.cell_info.grid(row = 0, column = 0, sticky = 'nw')
        self.cell_scroll.config(command = self.cell_info.yview)
        self.cell_scroll.bind('<MouseWheel>', self.scroll_cell_info)
        self.cell_info.bind('<MouseWheel>', self.scroll_cell_info)


        
        # GRID_FRAME:

        # scrollbar for grid_info canvas:
        self.grid_scroll = tk.Scrollbar(self.grid_frame, orient = 'vertical')
        self.grid_scroll.grid(row = 0, column = 1, padx = (5,0), sticky = 'ns')
        # grid_info canvas:
        self.grid_info = tk.Canvas(
            self.grid_frame,
            width = info.grid_info_width,
            background = 'white',
            yscrollcommand = self.grid_scroll.set,
            borderwidth = 0,
            highlightthickness = 0,
            name = 'grid_info'
        )
        self.grid_info.grid(row = 0, column = 0, sticky = 'nw')
        self.grid_scroll.config(command = self.grid_info.yview)
        # bind to mouse scroll:
        self.grid_scroll.bind('<MouseWheel>', self.scroll_grid_info)
        self.grid_info.bind('<MouseWheel>', self.scroll_grid_info)
        

        
        # DIAGRAM_BUTTONS_FRAME:
        
        # button to add to diagram:
        self.diagram_add_button = tk.Button(
            self.diagram_buttons_frame,
            text = 'Add',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.diagram_add
        )
        self.diagram_add_button.grid(row = 0, column = 0, padx = (0,13), sticky = 'ew')

        # button to delete from diagram:
        self.diagram_delete_button = tk.Button(
            self.diagram_buttons_frame,
            text = 'Delete',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.diagram_delete
        )
        self.diagram_delete_button.grid(row = 0, column = 1, padx = (7,7), sticky = 'ew')

        # button to cancel diagram:
        self.diagram_cancel_button = tk.Button(
            self.diagram_buttons_frame,
            text = 'Cancel',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.diagram_cancel
        )
        self.diagram_cancel_button.grid(row = 0, column = 2, padx = (13,0), sticky = 'ew')


        
        # BOUNDARY_FRAME:

        # button to add boundary:
        self.add_boundary_button = tk.Button(
            self.boundary_frame,
            text = 'Add points as bound',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = lambda : self.boundary_add('normal')
        )
        self.add_boundary_button.grid(row = 0, column = 0, padx = (0,10), sticky = 'ew')

        # button to add inverse boundary:
        self.add_inverse_boundary_button = tk.Button(
            self.boundary_frame,
            text = 'Add points as inverse bound',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = lambda : self.boundary_add('inverse')
        )
        self.add_inverse_boundary_button.grid(row = 0, column = 1, padx = (10,0), sticky = 'ew')

        # boundary_info_frame:
        self.boundary_info_frame = tk.Frame(self.boundary_frame, background = info.back_col, name = 'boundary_info_frame')
        self.boundary_info_frame.grid(row = 1, column = 0, columnspan = 2, pady = (20,0), sticky = 'new')

        # scrollbar for boundary_info canvas:
        self.boundary_scroll = tk.Scrollbar(self.boundary_info_frame, orient = 'vertical')
        self.boundary_scroll.grid(row = 0, column = 1, padx = (5,0), sticky = 'ns')
        # boundary_info canvas:
        self.boundary_info = tk.Canvas(
            self.boundary_info_frame,
            width = info.grid_info_width,
            height = info.boundary_info_canvas_height,
            background = 'white',
            yscrollcommand = self.boundary_scroll.set,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.boundary_info.grid(row = 0, column = 0, sticky = 'nw')
        self.boundary_scroll.config(command = self.boundary_info.yview)
        # bind to mouse scroll:
        self.boundary_scroll.bind('<MouseWheel>', self.scroll_boundary_info)
        self.boundary_info.bind('<MouseWheel>', self.scroll_boundary_info)


        ####################################################################################################
        
        # RUN:

        # get path to images and examples:
        info.intro_image = self.get_file_path(info.intro_image)
        info.popup_image = self.get_file_path(info.popup_image)
        for ex in info.example_sims:
            info.example_sims[ex] = self.get_file_path(info.example_sims[ex])

        # size entry_frame subframes:
        self.size_grid_frames()
        
        # set grid_mode to 'preset':
        info.grid_mode = 'intro'
        self.set_grid_mode()

        # add class instance to superclass:
        info.page_instance = self

        ####################################################################################################


    ####### OVERALL FUNCTIONS #######
    

    # determines the file path of the image or example file:
    def get_file_path(self, relative_path):
        try:
            # file in MEIPASS for Windows executable:
            base_path = sys._MEIPASS
            path = os.path.join(base_path, relative_path)
            fid = open(path, 'r')
        except:
            try:
                # file in data folder within same directory as main:
                base_path = os.path.abspath('.')
                path = os.path.join(base_path, 'data', relative_path)
                fid = open(path, 'r')
            except:
                # file in same directory as main:
                base_path = files('SODAsim')
                print('base_path: ' + base_path)
                path = os.path.join(base_path, 'data', relative_path)
                print('path: ' + path)
                fid = open(path, 'r')
            
        return path
    

    # fix the size of certain widget frames:
    def size_grid_frames(self):
        frames = [self.intro_frame, self.shape_menu_frame, self.coords_frame, self.propagation_frame, self.diagram_add_frame,
                  self.name_frame, self.color_frame, self.trans_frame, self.initial_frame, self.sim_buttons_frame,
                  self.compute_steps_frame, self.view_sim_frame, self.sim_status_frame, self.grid_frame, self.diagram_buttons_frame,
                  self.boundary_frame]
        
        # remove all entry_frame subframes:
        for frame in frames:
            frame.grid_remove()

        # fix frame inst_frame:
        self.inst_frame.grid()
        self.instructions.config(text = '.\n.\n.\n.')
        self.update()
        self.inst_frame.config(width = info.entry_frame_width, height = self.inst_frame.winfo_height())
        self.inst_frame.grid_propagate(0)

        # fix frame note_frame:
        self.note_frame.grid()
        self.note.config(text = '.\n.\n.')
        self.update()
        self.note_frame.config(width = info.entry_frame_width, height = self.note_frame.winfo_height())
        self.note_frame.grid_propagate(0)

        # find combined height of inst_frame, note_frame, back/next _button, and padding:
        info.min_widgets_height = self.inst_frame.winfo_height()+self.note_frame.winfo_height()+self.back_button.winfo_height()+30

        # fix frame entry_frame:
        self.entry_frame.grid()
        self.update()
        self.entry_frame.config(width = info.entry_frame_width, height = info.height-40-info.min_widgets_height)
        self.entry_frame.grid_propagate(0)

        # fix frame shape_menu_frame:
        self.shape_menu_frame.grid()
        self.update()
        self.shape_menu_frame.config(width = info.entry_frame_width, height = self.shape_menu_frame.winfo_height())
        self.shape_menu_frame.grid_propagate(0)
        self.shape_menu_frame.grid_remove()

        # fix frame propagation_frame:
        self.propagation_frame.grid()
        self.update()
        self.propagation_frame.config(width = info.entry_frame_width, height = self.propagation_frame.winfo_height())
        self.propagation_frame.grid_propagate(0)
        self.propagation_frame.grid_remove()

        # fix frame trans_frame:
        self.trans_frame.grid()
        self.update()
        self.trans_frame.config(width = info.entry_frame_width, height = self.trans_frame.winfo_height())
        self.trans_frame.grid_propagate(0)
        self.trans_frame.grid_remove()

        # fix frame sim_buttons_frame:
        self.sim_buttons_frame.grid()
        self.update()
        self.sim_buttons_frame.config(width = info.entry_frame_width, height = self.sim_buttons_frame.winfo_height())
        self.sim_buttons_frame.grid_propagate(0)
        self.sim_buttons_frame.grid_remove()




    # returns canvas location of x coordinate:
    def convert_x_to_grid(self, x):
        return info.canvas_dim*(x-info.x_min)/(info.x_max-info.x_min)


    # returns canvas location of y coordinate:
    def convert_y_to_grid(self, y):
        return info.canvas_dim-info.canvas_dim*(y-info.y_min)/(info.y_max-info.y_min)


    # adjusts x_min, x_max, y_min, and y_max as needed to accommodate data on canvas in grid_modes 'shape', 'neighbors', 'boundary', or 'propagation':
    def adjust_canvas_space(self):
        # find new minimums and maximums, with 5 as minimum:
        x_min = -5
        x_max = 5
        y_min = -5
        y_max = 5
        # vertices:
        if info.grid_mode in ['shape', 'neighbors', 'boundary'] and len(info.vertices) > 0:
            x_min = min(x_min, min([pt[0] for pt in info.vertices])-1)
            x_max = max(x_max, max([pt[0] for pt in info.vertices])+1)
            y_min = min(y_min, min([pt[1] for pt in info.vertices])-1)
            y_max = max(y_max, max([pt[1] for pt in info.vertices])+1)
        # neighbors:
        if info.grid_mode in ['neighbors', 'boundary'] and len(info.neighbors) > 0:
            x_min = min(x_min, min([min([pt[0] for pt in n]) for n in info.neighbors_xy])-1)
            x_max = max(x_max, max([max([pt[0] for pt in n]) for n in info.neighbors_xy])+1)
            y_min = min(y_min, min([min([pt[1] for pt in n]) for n in info.neighbors_xy])-1)
            y_max = max(y_max, max([max([pt[1] for pt in n]) for n in info.neighbors_xy])+1)
        # boundary_pts:
        if info.grid_mode == 'boundary' and len(info.boundary_pts) > 0:
            x_min = min(x_min, min([pt[0] for pt in info.boundary_pts])-1)
            x_max = max(x_max, max([pt[0] for pt in info.boundary_pts])+1)
            y_min = min(y_min, min([pt[1] for pt in info.boundary_pts])-1)
            y_max = max(y_max, max([pt[1] for pt in info.boundary_pts])+1)
        # boundary:
        if info.grid_mode in ['boundary', 'propagation']:
            # normal boundaries:
            if len(info.boundary) > 0:
                x_min = min(x_min, min([min([pt[0] for pt in bound]) for bound in info.boundary])-1)
                x_max = max(x_max, max([max([pt[0] for pt in bound]) for bound in info.boundary])+1)
                y_min = min(y_min, min([min([pt[1] for pt in bound]) for bound in info.boundary])-1)
                y_max = max(y_max, max([max([pt[1] for pt in bound]) for bound in info.boundary])+1)
            # inverse boundaries:
            if len(info.inverse_boundary) > 0:
                x_min = min(x_min, min([min([pt[0] for pt in bound]) for bound in info.inverse_boundary])-1)
                x_max = max(x_max, max([max([pt[0] for pt in bound]) for bound in info.inverse_boundary])+1)
                y_min = min(y_min, min([min([pt[1] for pt in bound]) for bound in info.inverse_boundary])-1)
                y_max = max(y_max, max([max([pt[1] for pt in bound]) for bound in info.inverse_boundary])+1)
        # ensure that canvas is still square:
        x_dim = x_max-x_min
        y_dim = y_max-y_min
        if x_dim < y_dim:
            x_min = x_min - (y_dim-x_dim)/2
            x_max = x_max + (y_dim-x_dim)/2
        elif y_dim < x_dim:
            y_min = y_min - (x_dim-y_dim)/2
            y_max = y_max + (x_dim-y_dim)/2
        # set canvas bounds:
        info.x_min = floor(x_min)
        info.x_max = ceil(x_max)
        info.y_min = floor(y_min)
        info.y_max = ceil(y_max)
        # update xy_intv:
        xy_dim = info.y_max-info.y_min
        if xy_dim <= 21:
            xy_intv = 1
        else:
            xy_intv = 5
            while floor(xy_dim/xy_intv) >= 21:
                xy_intv = xy_intv + 5
        info.xy_intv = xy_intv


    # draws relevant data on canvas C based on current grid_mode:
    def draw_canvas(self, C):
        # erase everything on canvas:
        C.delete('all')

        # show logo:
        if info.grid_mode == 'intro':
            self.intro_img = tk.PhotoImage(file = info.intro_image)
            C.create_image(0, 0, image = self.intro_img, anchor = 'nw')
            self.intro_canvas.config(scrollregion = (0, 0, info.canvas_dim-22, self.intro_img.height()))
        
        # draw neighbors if grid_mode is 'neighbors' or 'boundary':
        if info.grid_mode in ['neighbors', 'boundary'] and len(info.neighbors) > 0:
            # convert vertices to canvas coordinates:
            for n in range(0, len(info.neighbors_xy)):
                neighbor = info.neighbors_xy[n]
                pts_canv = [[self.convert_x_to_grid(pt[0]), self.convert_y_to_grid(pt[1])] for pt in neighbor]
                # draw polygon:
                C.create_polygon(pts_canv, fill = 'darkolivegreen1', outline = 'darkolivegreen4', width = 2)
                # add neighbor label if grid_mode is 'neighbors':
                if info.grid_mode == 'neighbors':
                    C.create_text(self.convert_x_to_grid(info.neighbors[n][0]), self.convert_y_to_grid(info.neighbors[n][1]), text = 'N' + str(n+1), fill = 'darkolivegreen4')

        # draw coordinate axis if grid_mode is not 'intro':
        if info.grid_mode != 'intro':
            x_lines = [0] + [k for k in range(info.xy_intv, info.x_max, info.xy_intv)] + [k for k in range(-info.xy_intv, info.x_min, -info.xy_intv)]
            for k in x_lines:
                x_canv = self.convert_x_to_grid(k)
                C.create_text(x_canv, info.canvas_dim + 10, text = str(k))
                if k == 0:
                    C.create_line(x_canv, 0, x_canv, info.canvas_dim, fill = 'blue', width = 2)
                else:
                    C.create_line(x_canv, 0, x_canv, info.canvas_dim, fill = info.graph_col, width = 1, dash = (1,1))
            y_lines = [0] + [k for k in range(info.xy_intv, info.y_max, info.xy_intv)] + [k for k in range(-info.xy_intv, info.y_min, -info.xy_intv)]
            for k in y_lines:
                y_canv = self.convert_y_to_grid(k)
                C.create_text(info.canvas_dim + 10, y_canv, text = str(k))
                if k == 0:
                    C.create_line(0, y_canv, info.canvas_dim, y_canv, fill = 'blue', width = 2)
                else:
                    C.create_line(0, y_canv, info.canvas_dim, y_canv, fill = info.graph_col, width = 1, dash = (1,1))

        # draw shape lines if grid_mode is 'preset' and shape selected is in select_vertices:
        if info.grid_mode == 'preset':
            preset = self.preset.get()
            if preset in info.select_vertices and preset != 'custom':
                # convert vertices to canvas coordinates:
                pts_canv = [[self.convert_x_to_grid(pt[0]), self.convert_y_to_grid(pt[1])] for pt in info.select_vertices[preset]]
                # connect points with lines:
                num_p = len(pts_canv)
                for p in range(0, num_p):
                    C.create_line(pts_canv[p][0], pts_canv[p][1], pts_canv[(p+1)%num_p][0], pts_canv[(p+1)%num_p][1], fill = 'hotpink', width = 3) 

        # draw shape if grid_mode is 'shape', 'neighbors', 'boundary', or 'propagation':
        if info.grid_mode in ['shape', 'neighbors', 'boundary', 'propagation'] and len(info.vertices) > 0:
            # convert vertices to canvas coordinates:
            pts_canv = [[self.convert_x_to_grid(pt[0]), self.convert_y_to_grid(pt[1])] for pt in info.vertices]
            # connect points with lines:
            if len(pts_canv) > 1:
                if info.grid_mode == 'shape':
                    col = 'hotpink'
                else:
                    col = 'red'
                num_p = len(info.vertices)
                for p in range(0, len(pts_canv)):
                    C.create_line(pts_canv[p][0], pts_canv[p][1], pts_canv[(p+1)%num_p][0], pts_canv[(p+1)%num_p][1], fill = col, width = 3, tags = ('shape')) 
            # draw points if grid_mode is 'shape':
            if info.grid_mode == 'shape':
                for pt in pts_canv:
                    C.create_oval(pt[0], pt[1], pt[0], pt[1], width = 10, outline = 'red')

        # draw boundary_pts if grid_mode is 'boundary':
        if info.grid_mode == 'boundary' and len(info.boundary_pts) > 0:
            # convert points to canvas coordinates:
            pts_canv = [[self.convert_x_to_grid(pt[0]), self.convert_y_to_grid(pt[1])] for pt in info.boundary_pts]
            # draw boundary_pts:
            for pt in pts_canv:
                C.create_oval(pt[0], pt[1], pt[0], pt[1], width = 10, outline = 'orange')
            # connect boundary_pts with dashed lines if more than one:
            num_pts = len(pts_canv)
            if num_pts == 2:
                C.create_line(pts_canv[0][0], pts_canv[0][1], pts_canv[1][0], pts_canv[1][1], width = 5, dash = (1,1), fill = 'orange')
            elif num_pts >= 3:
                C.create_polygon(pts_canv, width = 5, dash = (1,1), fill = '', outline = 'orange')

        # draw boundary if grid_mode is 'boundary' or 'propagation':
        if info.grid_mode in ['boundary', 'propagation']:
            for bound in info.boundary:
                # convert points to canvas coordinates:
                pts_canv = [[self.convert_x_to_grid(pt[0]), self.convert_y_to_grid(pt[1])] for pt in bound]
                # draw points:
                C.create_polygon(pts_canv, fill = '', outline = 'black', width = 3)
            for bound in info.inverse_boundary:
                # convert points to canvas coordinates:
                pts_canv = [[self.convert_x_to_grid(pt[0]), self.convert_y_to_grid(pt[1])] for pt in bound]
                # draw points:
                C.create_polygon(pts_canv, fill = '', outline = info.inverse_bound_col, width = 3)


    # scrolls canvas grid_info:
    def scroll_grid_info(self, event):
        if self.grid_info.yview() != (0.0, 1.0):
            self.grid_info.yview_scroll(ceil(-0.01*event.delta), 'units')


    # write information on grid_canvas according to current grid_mode:     
    def write_grid_info(self):
        # erase everything from grid_info:
        self.grid_info.delete('all')
        max_y = 0
        linespace = 15

        if info.grid_mode in ['shape', 'neighbors', 'boundary', 'add_state']:
            # get list of items:
            listo = []
            if info.grid_mode == 'shape':
                for k in info.vertices:
                    listo.append('(' + str(k[0]) + ', ' + str(k[1]) + ')')
            elif info.grid_mode == 'neighbors':
                for k in info.neighbors:
                    listo.append('(' + str(k[0]) + ', ' + str(k[1]) + ', ' + str(k[2]) + '°)')
            elif info.grid_mode == 'boundary':
                for k in info.boundary_pts:
                    listo.append('(' + str(k[0]) + ', ' + str(k[1]) + ')')
            elif info.grid_mode == 'add_state':
                if len(info.edit_state) > 0 and info.edit_state in info.trans:
                    for k in info.trans[info.edit_state]:
                        listo.append('→ ' + k)

            # write on grid_info canvas:
            p = 0
            for p in range(0, len(listo)):
                # list element:
                self.grid_info.create_text(2, p*linespace, text = listo[p], anchor = 'nw')
                # up:
                if p > 0:
                    up = self.grid_info.create_text(
                        info.grid_info_width - 150, p*linespace,
                        text = '↑',
                        activefill = 'red',
                        anchor = 'nw',
                        tags = (str(p))
                    )
                    self.grid_info.tag_bind(up, '<Button-1>', self.adj_up)
                # down:
                if p < len(listo) - 1:
                    down = self.grid_info.create_text(
                        info.grid_info_width - 100, p*linespace,
                        text = '↓',
                        activefill = 'red',
                        anchor = 'nw',
                        tags = (str(p))
                    )
                    self.grid_info.tag_bind(down, '<Button-1>', self.adj_down)
                # delete:
                if info.grid_mode in ['shape', 'neighbors', 'boundary']:
                    delete = self.grid_info.create_text(
                        info.grid_info_width - 2, p*linespace,
                        text = '[delete]',
                        activefill = 'red',
                        anchor = 'ne',
                        tags = (str(p))
                    )
                    self.grid_info.tag_bind(delete, '<Button-1>', self.adj_delete)

            max_y = (p+1)*linespace + 15
                
        
        elif info.grid_mode == 'state':
            # find list of incomplete properties:
            info.incomplete_props = []
            for prop in info.props_list:
                for state in info.states:
                    if state != ' ':
                        if (info.init_props[state][prop] is None or info.delta_props[state][prop] is None) and prop not in info.incomplete_props:
                            info.incomplete_props.append(prop)
                for t0 in info.trans:
                    for tf in info.trans[t0]:
                        if info.trans_props[(t0, tf)][prop] is None and prop not in info.incomplete_props:
                            info.incomplete_props.append(prop)
            # write:
            p = 0
            for p in range(0, len(info.props_list)):
                if info.props_list[p] in info.incomplete_props:
                    col = 'hotpink'
                else:
                    col = 'black'
                # list element:
                self.grid_info.create_text(
                    2, p*linespace,
                    text = info.props_list[p],
                    fill = col,
                    anchor = 'nw'
                )
                # edit:
                edit = self.grid_info.create_text(
                    info.grid_info_width-2, p*linespace,
                    text = '[edit]',
                    fill = col,
                    activefill = 'red',
                    anchor = 'ne',
                    tags = (info.props_list[p])
                )
                self.grid_info.tag_bind(edit, '<Button-1>', self.edit_prop)

            max_y = p*linespace + 15


        elif info.grid_mode == 'add_property':
            self.property_vals = {}
            pos = 0
            for state in info.states:
                if state != ' ':
                    self.property_vals[state] = {}
                    # write state:
                    self.grid_info.create_text(
                        2, pos,
                        text = 'STATE <' + state + '>',
                        font = ('Courier 14 bold'),
                        anchor = 'nw'
                    )
                    pos = pos + 30
                    # write label for init_val:
                    self.grid_info.create_text(
                        5, pos,
                        text = 'Initial value of property in this state at step 0:',
                        font = ('Helvetica 10'),
                        anchor = 'nw'
                    )
                    pos = pos + 20
                    # write entry for init_val:
                    self.property_vals[state]['init'] = ttk.Entry(self.grid_info, textvariable = StringVar(), width = info.OM_width)
                    self.grid_info.create_window(5, pos, window = self.property_vals[state]['init'], anchor = 'nw')

                    pos = pos + 30
                    # initial values after transition to state:
                    for t0 in info.trans:
                        if state in info.trans[t0]:
                            # write label for value upon transitioning to state:
                            self.grid_info.create_text(
                                5, pos,
                                text = 'Value of property in this state after transition',
                                font = ('Helvetica 10'),
                                anchor = 'nw'
                            )
                            pos = pos + 15
                            self.grid_info.create_text(
                                5, pos,
                                text = '\t' + t0 + ' → ' + state + ':',
                                font = ('Helvetica 10'),
                                anchor = 'nw'
                            )
                            pos = pos + 20
                            # write entry for trans_val:
                            self.property_vals[(t0, state)] = ttk.Entry(self.grid_info, textvariable = StringVar(), width = info.OM_width)
                            self.grid_info.create_window(5, pos, window = self.property_vals[(t0, state)], anchor = 'nw')
                            pos = pos + 30
                            
                    # write label for delta_val:
                    self.grid_info.create_text(
                        5, pos,
                        text = 'Change in value of property in this state during timestep:',
                        font = ('Helvetica 10'),
                        anchor = 'nw'
                    )
                    pos = pos + 20
                    # write entry for delta_val:
                    self.property_vals[state]['delta'] = ttk.Entry(self.grid_info, textvariable = StringVar(), width = info.OM_width)
                    self.grid_info.create_window(5, pos, window = self.property_vals[state]['delta'], anchor = 'nw')
                    pos = pos + 50

            max_y = pos + 15

        elif info.grid_mode == 'initial':
            # remaining cells:
            info.remaining_cells = len(info.shapes_list) - sum([len(info.initial_states[init]) for init in info.initial_states])
            
            self.grid_info.create_text(
                5, 0,
                text = 'Remaining shapes:',
                font = ('Courier 10 bold'),
                anchor = 'nw'
            )
            self.grid_info.create_text(
                200, 0,
                text = str(info.remaining_cells) + '/' + str(len(info.shapes_list)),
                font = ('Courier 10 bold'),
                anchor = 'nw',
                tags = ('_')
            )
            # each initial state:
            pos = 30
            for init in info.states:
                if init not in info.initial_states:
                    num = 0
                else:
                    num = len(info.initial_states[init])
                self.grid_info.create_text(
                    5, pos,
                    text = init,
                    fill = 'darkgreen',
                    font = ('Courier 8'),
                    anchor = 'nw'
                )
                self.grid_info.create_text(
                    200, pos,
                    text = str(num),
                    fill = 'darkgreen',
                    font = ('Courier 8'),
                    anchor = 'nw',
                    tags = (init)
                )
                pos = pos + 20

            max_y = pos - 5

            # activate or deactivate save_sim_button:
            if info.remaining_cells == 0:
                self.save_sim_button.config(state = tk.ACTIVE)
            else:
                self.save_sim_button.config(state = tk.DISABLED)

        # adjust scrollregion to capture all contents:
        max_y = max(max_y, self.grid_info.winfo_height())
        self.grid_info.config(scrollregion = (0, 0, self.grid_info.winfo_width(), max_y))


    # adds a point in grid_mode 'shape', 'neighbors', or 'boundary':
    def adj_add(self):
        problem = False
        
        # take in x:
        x_val = self.x_entry.get().strip()
        if self.is_float(x_val):
            x_val = float(x_val)
        else:
            problem = True
            self.note.config(text = 'x value is invalid.')
        # take in y:
        if not problem:
            y_val = self.y_entry.get().strip()
            if self.is_float(y_val):
                y_val = float(y_val)
            else:
                problem = True
                self.note.config(text = 'y value is invalid.')
        # take in rotation if grid_mode is 'neighbors':
        if not problem and info.grid_mode == 'neighbors':
            rot_val = self.theta_entry.get().strip()
            if self.is_float(rot_val):
                rot_val = float(rot_val)%360
            else:
                problem = True
                self.note.config(text = 'Rotation value is invalid.')

        # check that this is not a duplicate:
        if not problem:
            if info.grid_mode == 'shape':
                if [x_val, y_val] in info.vertices:
                    problem = True
                    self.note.config(text = 'This point has already been entered.')
            elif info.grid_mode == 'neighbors':
                if [x_val, y_val, rot_val] in info.neighbors:
                    problem = True
                    self.note.config(text = 'This neighbor has already been entered.')
            elif info.grid_mode == 'boundary':
                if [x_val, y_val] in info.boundary_pts:
                    problem = True
                    self.note.config(text = 'Boundaries and inverse boundaries may not contain the same point twice.')
                                 
        if not problem:
            # erase error:
            self.note.config(text = '')
            # erase fields:
            self.x_entry.delete(0, 'end')
            self.y_entry.delete(0, 'end')
            self.theta_entry.delete(0, 'end')
            # add point to appropriate list:
            if info.grid_mode == 'shape':
                info.vertices.append([x_val, y_val])
            elif info.grid_mode == 'neighbors':
                info.neighbors.append([x_val, y_val, rot_val])
                neighbor_xy = []
                for v in info.vertices:
                    neighbor_xy.append(self.rotate_point([x_val+v[0], y_val+v[1]], [x_val, y_val], rot_val))
                info.neighbors_xy.append(neighbor_xy)
            elif info.grid_mode == 'boundary':
                info.boundary_pts.append([x_val, y_val])
            # adjust canvas space:
            self.adjust_canvas_space()
            # redraw canvas:
            self.draw_canvas(self.canvas)
            # rewrite grid_info:
            self.write_grid_info()
            # set focus to x_entry if grid_mode is 'shape', 'neighbors', or 'boundary':
            if info.grid_mode in ['shape', 'neighbors', 'boundary']:
                self.x_entry.focus_set()
            # manage data:
            if info.grid_mode in ['shape', 'neighbors']:
                self.manage_data(['must propagate'])


    # triggered by clicking the up arrow on grid_info canvas when grid_mode is 'shape', 'neighbors', or 'boundary'; moves clicked item up one place:
    def adj_up(self, event):
        # get index of item:
        idx = int(self.grid_info.gettags(self.grid_info.find_withtag('current')[0])[0])
        # get new index:
        new_idx = idx-1
        # adjust list:
        if info.grid_mode == 'shape':
            temp = info.vertices[idx]
            info.vertices[idx] = info.vertices[new_idx]
            info.vertices[new_idx] = temp
            self.manage_data(['must propagate'])
        elif info.grid_mode == 'neighbors':
            temp = info.neighbors[idx]
            info.neighbors[idx] = info.neighbors[new_idx]
            info.neighbors[new_idx] = temp
            temp = info.neighbors_xy[idx]
            info.neighbors_xy[idx] = info.neighbors_xy[new_idx]
            info.neighbors_xy[new_idx] = temp
            self.manage_data(['must propagate', 'params changed', 'clear sim'])
        elif info.grid_mode == 'boundary':
            temp = info.boundary_pts[idx]
            info.boundary_pts[idx] = info.boundary_pts[new_idx]
            info.boundary_pts[new_idx] = temp
            self.manage_data(['params changed', 'clear sim'])
        elif info.grid_mode == 'add_state':
            trans_list = [tf for tf in info.trans[info.edit_state]]
            temp = trans_list[idx]
            trans_list[idx] = trans_list[new_idx]
            trans_list[new_idx] = temp
            info.trans[info.edit_state] = {tf : info.trans[info.edit_state][tf] for tf in trans_list}
            self.manage_data(['params changed', 'clear sim'])
            
        # redraw canvas if necessary:
        if info.grid_mode in ['shape', 'neighbors', 'boundary']:
            self.draw_canvas(self.canvas)
        # rewrite grid_info:
        self.write_grid_info()
        

    # triggered by clicking the down arrow on grid_info canvas when grid_mode is 'shape', 'neighbors', or 'boundary'; moves clicked item down one place:
    def adj_down(self, event):
        # get index of item:
        idx = int(self.grid_info.gettags(self.grid_info.find_withtag('current')[0])[0])
        # get new index:
        new_idx = idx+1
        # adjust list:
        if info.grid_mode == 'shape':
            temp = info.vertices[idx]
            info.vertices[idx] = info.vertices[new_idx]
            info.vertices[new_idx] = temp
            self.manage_data(['must propagate'])
        elif info.grid_mode == 'neighbors':
            temp = info.neighbors[idx]
            info.neighbors[idx] = info.neighbors[new_idx]
            info.neighbors[new_idx] = temp
            temp = info.neighbors_xy[idx]
            info.neighbors_xy[idx] = info.neighbors_xy[new_idx]
            info.neighbors_xy[new_idx] = temp
            self.manage_data(['must propagate', 'params changed', 'clear sim'])
        elif info.grid_mode == 'boundary':
            temp = info.boundary_pts[idx]
            info.boundary_pts[idx] = info.boundary_pts[new_idx]
            info.boundary_pts[new_idx] = temp
            self.manage_data(['params changed', 'clear sim'])
        elif info.grid_mode == 'add_state':
            trans_list = [tf for tf in info.trans[info.edit_state]]
            temp = trans_list[idx]
            trans_list[idx] = trans_list[new_idx]
            trans_list[new_idx] = temp
            info.trans[info.edit_state] = {tf : info.trans[info.edit_state][tf] for tf in trans_list}
            self.manage_data(['params changed', 'clear sim'])
            
        # redraw canvas if necessary:
        if info.grid_mode in ['shape', 'neighbors', 'boundary']:
            self.draw_canvas(self.canvas)
        # rewrite grid_info:
        self.write_grid_info()


    # triggered by clicking the 'delete' button on grid_info canvas when grid_mode is 'shape', 'neighbors', or 'boundary'; deletes clicked item:
    def adj_delete(self, event):
        # get index of item:
        idx = int(self.grid_info.gettags(self.grid_info.find_withtag('current')[0])[0])
        # adjust list:
        if info.grid_mode == 'shape':
            info.vertices.pop(idx)
            self.manage_data(['must propagate'])
        elif info.grid_mode == 'neighbors':
            info.neighbors.pop(idx)
            info.neighbors_xy.pop(idx)
            self.manage_data(['must propagate', 'params changed', 'clear sim'])
        elif info.grid_mode == 'boundary':
            info.boundary_pts.pop(idx)
            self.manage_data(['params changed', 'clear sim'])
        # adjust canvas space:
        self.adjust_canvas_space()
        # redraw canvas:
        self.draw_canvas(self.canvas)
        # rewrite grid_info:
        self.write_grid_info()


    # triggered when 'Back' button is clicked and changes grid_mode to previous grid_mode:
    def back(self):
        # adjust canvas space:
        self.adjust_canvas_space()
        
        # adjust grid_mode:
        if info.grid_mode == 'preset':
            info.grid_mode = 'intro'
        elif info.grid_mode == 'shape':
            info.grid_mode = 'preset'
        elif info.grid_mode == 'neighbors':
            info.grid_mode = 'shape'
        elif info.grid_mode == 'boundary':
            info.grid_mode = 'neighbors'
        elif info.grid_mode == 'propagation':
            info.grid_mode = 'boundary'
        elif info.grid_mode == 'state':
            info.grid_mode = 'propagation'
        elif info.grid_mode in ['add_state', 'add_trans', 'add_property']:
            info.grid_mode = 'state'
        elif info.grid_mode == 'initial':
            info.grid_mode = 'state'
        elif info.grid_mode == 'sim':
            info.grid_mode = 'initial'
        elif info.grid_mode in ['add_steps', 'view_sim', 'play_sim']:
            info.grid_mode = 'sim'
            
        # call set_grid_mode:
        self.set_grid_mode()


    # triggered when 'Next' button is clicked; checks inputs of current grid_mode and changes grid_mode to next grid_mode if no errors exist:
    def next(self):
        problem = False
        # check and save entered info:

        # if grid_mode is 'intro':
        #   * if intro_choice is 'example', an example must be selected on example_menu
        #   * if intro_choice is 'saved', the filename of a valid saved simulation must be in saved_sim_entry
        if info.grid_mode == 'intro':
            intro_choice = info.intro_choice.get()
            if len(intro_choice) == 0:
                problem = True
                self.note.config(text = 'Make a selection above.')
            elif intro_choice in ['example', 'saved'] and info.params_file_hash is None:
                problem = True
                self.note.config(text = intro_choice[0].upper() + intro_choice[1:] + ' simulation not loaded.')
                info.intro_choice.set('')
            else:
                next_mode = 'preset'                    
        
        # if grid_mode is 'preset':
        #   * if a parameters file was loaded and simulation has not been altered, do nothing
        #   * else load vertices and neighbors appropriately
        if info.grid_mode == 'preset':
            preset = self.preset.get()
            if preset == 'Select a shape':
                problem = True
                self.note.config(text = 'Select a shape option.')
            elif preset != info.preset:
                info.preset = preset
                if preset == 'custom':
                    info.vertices = []
                    info.neighbors = []
                else:
                    info.vertices = info.select_vertices[preset]
                    info.neighbors = info.select_neighbors[preset]
                self.manage_data(['must propagate', 'clear initial states'])
            next_mode = 'shape'

        # if grid_mode is 'shape', check that at least 3 points were entered:
        elif info.grid_mode == 'shape':
            if len(info.vertices) >= 3:
                # check that shape is a polygon:
                if self.is_polygon(info.vertices):
                    if self.point_in_poly([0, 0], info.vertices):
                        next_mode = 'neighbors'
                        # if there are neighbors, compute neighbor_xy:
                        info.neighbors_xy = []
                        for n in info.neighbors:
                            neighbor_xy = []
                            for v in info.vertices:
                                neighbor_xy.append(self.rotate_point([n[0]+v[0], n[1]+v[1]], [n[0], n[1]], n[2]))
                            info.neighbors_xy.append(neighbor_xy)
                    else:
                        problem = True
                        self.note.config(text = 'Shape must include origin.')
                else:
                    problem = True
                    self.note.config(text = 'Shape must be a polygon with sides that intersect only at endpoints.')
            else:
                problem = True
                self.note.config(text = 'Enter at least 3 points enclosing a polygon before proceeding.')

        # if grid_mode is 'neighbors':
        #   * eliminate any boundaries
        elif info.grid_mode == 'neighbors':
            next_mode = 'boundary'

        # if grid_mode is 'boundary', check that:
        #   * at least one boundary exists
        #   * shape is inside at least one boundary:
        #   * no inverse boundaries overlap shape
        elif info.grid_mode == 'boundary':
            if len(info.boundary) >= 1:
                if any(self.poly_in_poly(info.vertices, b) for b in info.boundary):
                    if not any(self.poly_overlap_poly(info.vertices, b) for b in info.inverse_boundary):
                        next_mode = 'propagation'
                        info.boundary_pts = []
                    else:
                        problem = True
                        self.note.config(text = 'No inverse boundaries may overlap shape.')
                else:
                    problem = True
                    self.note.config(text = 'At least one boundary must fully enclose shape.')
            else:
                problem = True
                self.note.config(text = 'Add at least one boundary to enclose shapes.')

        # if grid_mode is 'propagation':
        elif info.grid_mode == 'propagation':
            next_mode = 'state'

        # if grid_mode is 'state':
        elif info.grid_mode == 'state':
            self.note.config(text = 'Checking inputs...')

            # check that at least one state has been entered:
            if ' ' in info.states:
                problem = True
                self.note.config(text = 'Add at least one state.')
            # check that there are no incomplete transitions:
            elif any(info.trans[t0][tf] is None for t0 in info.trans for tf in info.trans[t0]):
                problem = True
                self.note.config(text = 'Click on pink transition(s) to supply a transition condition.')
            # check that there are no incomplete properties:
            elif len(info.incomplete_props) > 0:
                problem = True
                self.note.config(text = 'Use the [edit] button to fill in all shape property values for properties shown above in red.')

            # check that all sets of one or more contiguous letters + letters/numbers are a reserved keyword, state name, or property name:
            else:
                # check transitions and trans_props:
                trans_list = []
                for t0 in info.trans:
                    for tf in info.trans[t0]:
                        trans_list.append((t0, tf))
                t = 0
                while not problem and t < len(trans_list):
                    t0 = trans_list[t][0]
                    tf = trans_list[t][1]
                    # check trans:
                    msg = self.check_expression(info.trans[t0][tf])
                    if len(msg) > 0:
                        problem = True
                        self.note.config(text = 'Error in transition expression from state <' + t0 + '> to state <' + tf + '>: ' + msg)
                    # check trans_props:
                    if not problem:
                        p = 0
                        while not problem and p < len(info.props_list):
                            prop = info.props_list[p]
                            msg = self.check_expression(info.trans_props[(t0, tf)][prop])
                            if len(msg) > 0:
                                problem = True
                                self.note.config(text = 'Error in expression assigning value for property <' + prop + '> after transition from state <' + t0 + '> to state <' + tf + '>: ' + msg)
                            else:
                                p = p + 1
                    t = t + 1
                
                # check init_props and delta_props:
                if len(info.props_list) > 0:
                    s = 0
                    while not problem and s < len(info.states_list):
                        state = info.states_list[s]
                        p = 0
                        while not problem and p < len(info.props_list):
                            prop = info.props_list[p]
                            # check init_props:
                            msg = self.check_expression(info.init_props[state][prop])
                            if len(msg) > 0:
                                problem = True
                                self.note.config(text = 'Error in expression assigning initial property <' + prop + '> value to state <' + state + '>: ' + msg)
                            # check delta_props:
                            msg = self.check_expression(info.delta_props[state][prop])
                            if len(msg) > 0:
                                problem = True
                                self.note.config(text = 'Error in expression assigning change in property <' + prop + '> value to state <' + state + '>: ' + msg)
                            p = p + 1
                        s = s + 1
            
            if not problem:
                next_mode = 'initial'
                # save initial_states to determine if they change:
                info.orig_initial_states = {s : [c for c in info.initial_states[s]] for s in info.initial_states}
                # fill in options of state_select menu:
                self.state_menu['menu'].delete(0, 'end')
                for state in info.states:
                    self.state_menu['menu'].add_command(label = state + ' (' + info.states[state] + ')', command = tk._setit(self.state_select, state))

        # if grid_mode is 'add_state', 'add_trans', or 'add_property':
        elif info.grid_mode in ['add_state', 'add_trans', 'add_property']:
            problem = True
            self.note.config(text = 'Close this menu before moving to next step.')

        # if grid_mode is 'initial':
        elif info.grid_mode == 'initial':
            # check that all cells are assigned to an initial state:
            if info.remaining_cells == 0:
                next_mode = 'sim'
                # manage data if initial_states has changed:
                if info.orig_initial_states != info.initial_states:
                    info.sim_cleared = False
                    self.manage_data(['params changed', 'clear sim'])
                # populate properties in view_menu:
                self.view_menu['menu'].delete(0, 'end')
                self.view_menu['menu'].add_command(label = 'states', command = tk._setit(self.view_category, 'states'))
                for prop in info.props_list:
                    self.view_menu['menu'].add_command(label = prop, command = tk._setit(self.view_category, prop))
            else:
                problem = True
                self.note.config(text = 'All shapes must be assigned to an initial state.')

        if not problem:
            # adjust grid_mode
            info.grid_mode = next_mode
            # call set_grid_mode:
            self.set_grid_mode()


    # returns a hex code color value corresponding to scalar val on range [min_val:max_val] in terms of color_scheme
    #   if val < min_val, returns white; if val > max_val, returns black
    def hex_color_code(self, val, min_val, max_val, color_scheme):
        if val < min_val:
            hex_val = '#FFFFFF'
        elif val > max_val:
            hex_val = '#000000'
        else:
            # scale val to be on [0.0, 1.0]:
            if min_val == max_val:
                val = 1
            else:
                val = (val-min_val)/(max_val-min_val)
            # convert val to RGB triplicate on [0, 255]:
            if color_scheme == 'rainbow':
                RGB = [127.5*sin(5*pi/3*(val+1.5))+127.5, 127.5*sin(5*pi/3*(val+3.5))+127.5, 127.5*sin(5*pi/3*(val+5.5))+127.5]
                
            elif color_scheme == 'pastel rainbow':
                RGB = [63.75*sin(5*pi/3*(val+1.5))+191.25, 63.75*sin(5*pi/3*(val+3.5))+191.25, 63.75*sin(5*pi/3*(val+5.5))+191.25]
                
            elif color_scheme == 'blue → red':
                RGB = [127.5*sin(pi*(val+1.5))+127.5, 0, 127.5*sin(pi*(val+0.5))+127.5]
                
            elif color_scheme == 'grayscale':
                RGB = [-204*val+229.5, -204*val+229.5, -204*val+229.5]
                
            # convert RGB triplicate to hex value:
            RGB = [floor(c) for c in RGB]
            hex_val = '#{:02X}{:02X}{:02X}'.format(*RGB)
        
        return hex_val


    # returns True is string str_num can be converted to a float, else returns False:
    def is_float(self, str_num):
        result = True
        try:
            num = float(str_num)
        except:
            result = False

        return result


    # adjusts widgets and data to grid_mode info.grid_mode:
    def set_grid_mode(self):
        # ADJUST GRID WIDGETS:

        # instructions:
        self.instructions.config(text = info.inst_text[info.grid_mode])

        # canvases:
        if info.grid_mode == 'intro':
            self.intro_canvas_frame.grid()
            self.canvas.grid_remove()
            self.sim_canvas.grid_remove()
            self.state_canvas.grid_remove()
        elif info.grid_mode in ['preset', 'shape', 'neighbors', 'boundary']:
            self.intro_canvas_frame.grid_remove()
            self.canvas.grid()
            self.sim_canvas.grid_remove()
            self.state_canvas.grid_remove()
        elif info.grid_mode in ['propagation', 'initial', 'sim', 'add_steps', 'view_sim', 'play_sim']:
            self.intro_canvas_frame.grid_remove()
            self.sim_canvas.grid()
            self.canvas.grid_remove()
            self.state_canvas.grid_remove()
        elif info.grid_mode in ['state', 'add_state', 'add_trans', 'add_property']:
            self.intro_canvas_frame.grid_remove()
            self.state_canvas.grid()
            self.canvas.grid_remove()
            self.sim_canvas.grid_remove()

        # intro_frame:
        if info.grid_mode == 'intro':
            self.intro_frame.grid()
        else:
            self.intro_frame.grid_remove()

        # shape_menu_frame:
        if info.grid_mode == 'preset':
            self.shape_menu_frame.grid()
        else:
            self.shape_menu_frame.grid_remove()

        # coords_frame, theta_label, and theta_entry:
        if info.grid_mode in ['shape', 'neighbors', 'boundary']:
            self.coords_frame.grid()
            self.x_entry.delete(0, 'end')
            self.y_entry.delete(0, 'end')
            self.x_entry.focus_set()
            if info.grid_mode == 'neighbors':
                self.theta_label.grid()
                self.theta_entry.grid()
                self.theta_entry.delete(0, 'end')
            else:
                self.theta_label.grid_remove()
                self.theta_entry.grid_remove()
        else:
            self.coords_frame.grid_remove()
        
        # propagation_frame:
        if info.grid_mode == 'propagation':
            self.propagation_frame.grid()
            self.prop_button.config(state = tk.NORMAL)
            self.pause_prop_button.config(state = tk.DISABLED)
            self.total_cells_label.config(text = 'Total shapes: ' + str(len(info.shapes_list)))
        else:
            self.propagation_frame.grid_remove()

        # diagram_add_frame:
        if info.grid_mode == 'state':
            self.diagram_add_frame.grid()
        else:
            self.diagram_add_frame.grid_remove()

        # name_frame:
        if info.grid_mode in ['add_state', 'add_property']:
            self.name_entry.delete(0, 'end')
            self.name_frame.grid()
            self.name_entry.focus_set()
        else:
            self.name_frame.grid_remove()

        # color_frame:
        if info.grid_mode == 'add_state':
            self.state_color.set('Select a color')
            self.color_frame.grid()
        else:
            self.color_frame.grid_remove()

        # trans_frame:
        if info.grid_mode == 'add_trans':
            self.init_menu.config(state = tk.NORMAL)
            self.final_menu.config(state = tk.NORMAL)
            self.init_state.set('Select an initial state')
            self.final_state.set('Select a final state')
            self.trans_frame.grid()
        else:
            self.trans_frame.grid_remove()

        # initial_frame:
        if info.grid_mode == 'initial':
            self.state_select.set('Select a state')
            self.initial_frame.grid()
        else:
            self.initial_frame.grid_remove()

        # sim_buttons_frame:
        if info.grid_mode in ['sim', 'add_steps', 'view_sim', 'play_sim']:
            self.sim_buttons_frame.grid()
        else:
            self.sim_buttons_frame.grid_remove()

        # compute_steps_frame:
        if info.grid_mode == 'add_steps':
            self.compute_steps_frame.grid()
        else:
            self.compute_steps_frame.grid_remove()

        # view_sim_frame:
        if info.grid_mode == 'view_sim':
            self.view_sim_frame.grid()
            self.incr_entry.focus_set()
            if info.view_category is None or info.view_category == 'states':
                self.sim_prop_frame.grid_remove()
            else:
                self.sim_prop_frame.grid()
        else:
            self.view_sim_frame.grid_remove()

        # sim_status_frame:
        if info.grid_mode == 'play_sim':
            self.sim_status_frame.grid()
        else:
            self.sim_status_frame.grid_remove()
            info.step_info = {}

        # diagram_buttons_frame:
        if info.grid_mode in ['add_state', 'add_trans', 'add_property']:
            self.diagram_buttons_frame.grid()
            self.name_entry.config(state = tk.NORMAL)
        else:
            self.diagram_buttons_frame.grid_remove()

        # boundary_frame:
        if info.grid_mode == 'boundary':
            self.boundary_frame.grid()
        else:
            self.boundary_frame.grid_remove()

        self.update()

        # set grid_frame to appropriate size:
        if info.grid_mode in ['shape', 'neighbors', 'boundary', 'state', 'add_state', 'add_property', 'initial']:
            self.grid_frame.grid()
            if info.grid_mode == 'shape':
                self.grid_info.config(height = info.height - 60 - info.min_widgets_height - self.coords_frame.winfo_height())
            elif info.grid_mode == 'neighbors':
                self.grid_info.config(height = info.height - 60 - info.min_widgets_height - self.coords_frame.winfo_height())
            elif info.grid_mode == 'boundary':
                self.grid_info.config(height = info.height - 80 - info.min_widgets_height - self.coords_frame.winfo_height() - self.boundary_frame.winfo_height())
            elif info.grid_mode == 'state':
                self.grid_info.config(height = info.height - 60 - info.min_widgets_height - self.diagram_add_frame.winfo_height())
            elif info.grid_mode == 'add_state':
                self.grid_info.config(height = info.height - 80 - info.min_widgets_height - self.name_frame.winfo_height() - self.color_frame.winfo_height() - self.diagram_buttons_frame.winfo_height())
            elif info.grid_mode == 'add_property':
                self.grid_info.config(height = info.height - 80 - info.min_widgets_height - self.name_frame.winfo_height() - self.diagram_buttons_frame.winfo_height())
            elif info.grid_mode == 'initial':
                self.grid_info.config(height = info.height - 60 - info.min_widgets_height - self.initial_frame.winfo_height())
        else:
            self.grid_frame.grid_remove()
        self.update()

        # CONFIGURE WIDGETS ACCORDING TO GRID_MODE:

        # note:
        self.note.config(text = '')

        # draw canvas:
        if info.grid_mode == 'intro':
            self.draw_canvas(self.intro_canvas)
        elif info.grid_mode in ['preset', 'shape', 'neighbors', 'boundary']:
            # adjust canvas space:
            self.adjust_canvas_space()
            # redraw canvas:
            self.draw_canvas(self.canvas)
         
        # rewrite grid_info:
        if info.grid_mode in ['shape', 'neighbors', 'boundary', 'state', 'add_state', 'add_trans', 'add_property', 'initial']:
            self.write_grid_info()

        # rewrite boundary info:
        if info.grid_mode == 'boundary':
            self.write_boundary_info()

        # grid_mode 'propagation':
        if info.grid_mode == 'propagation':
            if len(info.shapes_list) == 0:
                self.draw_canvas(self.sim_canvas)
            else:
                for c in info.shape_IDs:
                    self.sim_canvas.itemconfig(info.shape_IDs[c], fill = info.canvas_col, outline = 'black')

        # grid_mode 'state':
        if info.grid_mode == 'state':
            self.draw_state_canvas()

        # grid_mode 'initial':
        # color polygons according to initial_states and bind polygons of grid to function select_cell by clicking if grid_mode is 'initial':
        if info.grid_mode == 'initial':
            # color cells according to initial_states:
            for state in info.initial_states:
                col = info.states[state]
                for s in info.initial_states[state]:
                    self.sim_canvas.itemconfig(info.shape_IDs[s], fill = col, outline = 'black')
            # color remaining cells canvas_col:
            rem_cells = [c for c in range(0, len(info.shapes_list)) if not any(c in info.initial_states[init] for init in info.initial_states)]
            for s in rem_cells:
                self.sim_canvas.itemconfig(info.shape_IDs[s], fill = info.canvas_col, outline = 'black')
            # bind cells to function select_cell():
            for s in info.shape_IDs:
                self.sim_canvas.tag_bind(info.shape_IDs[s], '<Button-1>', self.select_cell)
        # unbind cells from function select_cell when in grid_mode 'sim':
        elif info.grid_mode == 'sim':
            for s in info.shape_IDs:
                self.sim_canvas.tag_unbind(info.shape_IDs[s], '<Button-1>')

        # grid_mode 'sim':
        if info.grid_mode == 'sim' and len(info.prev_states) == 0:
            self.new_sim()

        # grid_mode 'view_sim':
        if info.grid_mode == 'view_sim':
            # enable view_sim_frame widgets:
            self.compile_sim_button.config(state = tk.NORMAL)
            self.incr_entry.config(state = tk.NORMAL)

        # grid_mode 'play_sim':
        if info.grid_mode == 'play_sim':
            # recompute step_move:
            if info.max_timestep == 0:
                info.step_move = 0
            else:
                info.step_move = (info.indicator_dims[1]-info.indicator_dims[0])/info.max_timestep
            # enable/set sim_status_frame widgets:
            self.play_sim_button.config(state = tk.NORMAL)
            self.pause_sim_button.config(state = tk.DISABLED)
            self.set_indicator_position(info.timestep)
            self.step_entry.delete(0, 'end')
            self.step_entry.insert(0, str(info.timestep))
            self.sim_status_canvas.itemconfig(self.last_step, text = str(info.max_timestep))

        # view_cell:
        if info.grid_mode in ['propagation', 'initial'] and info.view_cell is not None:
            self.sim_canvas.itemconfig(info.shape_IDs[info.view_cell], width = 1, outline = 'black')
            info.view_cell = None

        # back button:
        if info.grid_mode == 'intro':
            self.back_button.grid_remove()
        else:
            self.back_button.grid()
            
        # next button:
        if info.grid_mode in ['sim', 'add_steps', 'view_sim', 'play_sim']:
            self.next_button.grid_remove()
        elif info.grid_mode == 'propagation' and len(info.shapes_list) == 0:
            self.next_button.config(state = tk.DISABLED)
        else:
            self.next_button.grid()
            self.next_button.config(state = tk.NORMAL)

        self.update()
    

    # when a parameter is adjusted, resets dependent parameters as needed:
    def manage_data(self, cases):
        k = 0
        while k < len(cases):
            case = cases[k]

            # must delete all parameters if:
                # intro mode 'new' is selected
            if case == 'new params':
                info.preset = None
                self.preset.set('Select a shape')
                info.vertices = []
                info.neighbors = []
                info.neighbors_xy = []
                info.boundary_pts = []
                info.boundary = []
                info.inverse_boundary = []
                if 'params changed' not in cases:
                    cases.append('params changed')
                if 'must propagate' not in cases:
                    cases.append('must propagate')
                if 'clear initial states' not in cases:
                    cases.append('clear initial states')
            
            # must propagate cells if:
                # shape is selected in 'preset'
                # vertex is added/deleted/moved
                # neighbor is added/deleted/moved
                # boundary added/deleted/moved
                # inverse boundary added/deleted/moved
            elif case == 'must propagate':
                info.prop_cell = 0
                info.shapes_list = []
                info.neighbors_list = []
                for c in info.shape_IDs:
                    self.sim_canvas.delete(info.shape_IDs[c])
                info.shape_IDs = {}
                if 'edit initial states' not in cases:
                    cases.append('edit initial states')

            # must edit initial_states if:
                # cells propagated
                # state added/deleted
            elif case == 'edit initial states':
                for s in info.states_list:
                    if s not in info.initial_states:
                        info.initial_states[s] = []
                info.initial_states = {s : info.initial_states[s] for s in info.states_list}
                if 'clear sim' not in cases:
                    cases.append('clear sim')

            # must clear initial_states if:
                # boundary added/deleted
            elif case == 'clear initial states':
                info.initial_states = {s : [] for s in info.states_list}
                if 'clear sim' not in cases:
                    cases.append('clear sim')

            # must reset params_file if:
                # neighbor added/deleted/moved
                # boundary added/deleted/moved
                # number of cells from propagation has changed
                # state added/deleted
                # transition added/deleted/changed
                # property added/deleted/changed
                # initial_states changed
            elif case == 'params changed':
                info.params_file_hash = None

            # must clear STEPS.txt file and other simulation info if:
                # neighbor added/deleted/moved
                # boundary added/deleted/moved
                # number of cells from propagation has changed
                # state added/deleted
                # transition added/deleted/changed
                # property added/deleted/changed
                # initial_states changed
                # new simulation started
            elif case == 'clear sim':
                if not info.sim_cleared:
                    steps_fid = open('STEPS.txt', 'a')
                    steps_fid.truncate(0)
                    steps_fid.close()
                    info.step_lines = {}
                    info.timestep = 0
                    info.max_timestep = 0
                    if info.view_cell is not None:
                        self.sim_canvas.itemconfig(info.shape_IDs[info.view_cell], width = 1, outline = 'black')
                        info.view_cell = None
                    info.view_category = None
                    self.color_scheme.set('Select color scheme')
                    self.min_prop_entry.delete(0, 'end')
                    self.max_prop_entry.delete(0, 'end')
                    info.fixed_step_vals = {}
                    info.prev_states = {}
                    info.prev_props = {}
                    info.step_states = {}
                    info.step_props = {}
                    info.state_counts = {}
                    info.prop_means = {}
                    self.view_category.set('Select view')
                    self.incr_entry.config(state = tk.NORMAL)
                    self.incr_entry.delete(0, 'end')
                    self.cell_info.config(scrollregion = (0, 0, info.sim_status_canvas_width - 25, info.sim_status_canvas_height))
                    if 'clear sim_data' not in cases:
                        cases.append('clear sim_data')
                    info.sim_cleared = True

            # must clear sim_data if:
                # <clear_sim_data>
                # visible_shapes changed
                # view_category changed
                # (computed steps missing from sim_data will be compiled)
            elif case == 'clear sim_data':
                info.sim_data = {}
                info.step_info = {}
                if 'clear sim_colors' not in cases:
                    cases.append('clear sim_colors')

            # must clear sim_colors if:
                # <clear sim_colors>
                # state color changed
                # color_scheme changed
                # sim_colors highest step less than max_timestep and min_prop and/or max_prop is None
                # min_prop or max_prop changed from value in info
                # (computed steps missing from sim_colors will be compiled)
            elif case == 'clear sim_colors':
                info.sim_colors = {}
                if 'recompute step time' not in cases:
                    cases.append('recompute step time')

            # must recompute step time 'time_incr' if:
                # <recompute step time>
                # incr_entry changed
            elif case == 'recompute step time':
                info.time_incr = None

            # move to next case:
            k = k + 1


    ####### PARAM FUNCTIONS #######


    # scrolls canvas intro_canvas:
    def scroll_intro(self, event):
        if self.intro_canvas.yview() != (0.0, 1.0):
            self.intro_canvas.yview_scroll(ceil(-0.01*event.delta), 'units')


    # when intro_choice is selected, delete dependent parameters if needed and open popup window if needed:
    def set_intro_mode(self):
        # erase note:
        self.note.config(text = '')
        # reconfigure intro_mode widgets:
        intro_choice = info.intro_choice.get()
        if intro_choice == 'new':
            self.manage_data(['new params'])
        else:
            if intro_choice == 'example':
                info.popup_content = ['load', 'example']
            elif intro_choice == 'saved':
                info.popup_content = ['load', 'params']
            # open popup:
            window = save_or_load_popup(self)
            window.grab_set()
            

    # checks that a boundary or inverse boundary is valid and adds it if so:
    def boundary_add(self, category):
        num_pts = len(info.boundary_pts)
        problem = False
        if category == 'normal':
            # check that boundary has 3+ points:
            if num_pts < 3:
                problem = True
                self.note.config(text = 'Boundary requires three or more points enclosing a polygon.')
            # check that boundary is a polygon:
            elif not self.is_polygon(info.boundary_pts):
                problem = True
                self.note.config(text = 'Boundary must be a polygon (collinear line segments are prohibited).')
            # else add to boundary:
            else:
                info.boundary.append(info.boundary_pts)
        elif category == 'inverse':
            # check that inverse boundary has 1+ points:
            if num_pts < 1:
                problem = True
                self.note.config(text = 'Inverse boundary requires one or more points.')
            # if inverse boundary has 3+ points, check that inverse boundary is a polygon:
            elif num_pts >= 3 and not self.is_polygon(info.boundary_pts):
                problem = True
                self.note.config(text = 'Inverse boundary must be a polygon if it has three or more points.')
            # else add to inverse_boundary:
            else:
                info.inverse_boundary.append(info.boundary_pts)

        if not problem:
            # erase note:
            self.note.config(text = '')
            # clear boundary_pts:
            info.boundary_pts = []
            # rewrite grid_info and boundary_info:
            self.write_grid_info()
            self.write_boundary_info()
            # clear initial states:
            self.manage_data(['must propagate', 'clear initial states'])
            # focus on x_entry:
            self.x_entry.focus_set()
            # draw canvas:
            self.draw_canvas(self.canvas)
            # scroll to bottom of canvas:
            self.canvas.yview_moveto(1.0)


    # triggered by clicking on a boundary on boundary_info canvas; removes boundary from data and lists points on grid_info canvas for editing:
    def boundary_edit(self, event):
        # get category and index of item:
        tags = self.boundary_info.gettags(self.boundary_info.find_withtag('current')[0])
        category = tags[0]
        idx = int(tags[1])
        # assign this boundary as boundary_pts and delete boundary:
        if category == 'normal':
            info.boundary_pts = info.boundary[idx]
            info.boundary.pop(idx)
        elif category == 'inverse':
            info.boundary_pts = info.inverse_boundary[idx]
            info.inverse_boundary.pop(idx)
        # rewrite grid_info and boundary_info:
        self.write_grid_info()
        self.write_boundary_info()
        # redraw canvas:
        self.draw_canvas(self.canvas)


    # deletes a boundary:
    def boundary_delete(self, event):
        # get category and index of item:
        tags = self.boundary_info.gettags(self.boundary_info.find_withtag('current')[0])
        category = tags[0]
        idx = int(tags[1])
        # delete this boundary:
        if category == 'normal':
            info.boundary.pop(idx)
        elif category == 'inverse':
            info.inverse_boundary.pop(idx)
        # clear initial_states:
        self.manage_data(['clear initial states'])
        # rewrite grid_info and boundary_info:
        self.write_boundary_info()
        # adjust canvas space and redraw canvas:
        self.adjust_canvas_space()
        self.draw_canvas(self.canvas)


    # scrolls canvas boundary_info:
    def scroll_boundary_info(self, event):
        if self.boundary_info.yview() != (0.0, 1.0):
            self.boundary_info.yview_scroll(ceil(-0.01*event.delta), 'units')


    # writes list of boundaries and inverse boundaries on boundary_info canvas:
    def write_boundary_info(self):
        # erase everything from boundary_info:
        self.boundary_info.delete('all')

        # write:
        linespace = 15
        h = 0
        for k in [0, 1]:
            if k == 0:
                bounds = info.boundary
                col = 'black'
                tag = 'normal'
            else:
                bounds = info.inverse_boundary
                col = info.inverse_bound_col
                tag = 'inverse'
                
            for b in range(0, len(bounds)):
                # get lines of text:
                pts_text = ['(' + str(pt[0]) + ', ' + str(pt[1]) + ')' for pt in bounds[b]]
                bound_lines = [pts_text[0]]
                for p in range(1, len(pts_text)):
                    pt = pts_text[p]
                    if len(bound_lines[-1])+len(pt)+2 <= 40:
                        bound_lines[-1] = bound_lines[-1] + ', ' + pt
                    else:
                        bound_lines[-1] = bound_lines[-1] + ','
                        bound_lines.append(pt)

                # write first line:
                self.boundary_info.create_text(
                    2, h,
                    text = bound_lines[0],
                    fill = col,
                    anchor = 'nw'
                )
                # edit:
                edit = self.boundary_info.create_text(
                    info.grid_info_width - 70, h,
                    text = '[edit]',
                    activefill = 'red',
                    anchor = 'ne',
                    tags = (tag, str(b))
                )
                self.boundary_info.tag_bind(edit, '<Button-1>', self.boundary_edit)
                # delete:
                delete = self.boundary_info.create_text(
                    info.grid_info_width - 2, h,
                    text = '[delete]',
                    activefill = 'red',
                    anchor = 'ne',
                    tags = (tag, str(b))
                )
                self.boundary_info.tag_bind(delete, '<Button-1>', self.boundary_delete)
                # remaining lines of boundary points:
                for k in range(1, len(bound_lines)):
                    h = h + linespace
                    self.boundary_info.create_text(
                        2, h,
                        text = bound_lines[k],
                        fill = col,
                        anchor = 'nw'
                    )
                    
                # add extra space at end:
                h = h + 2*linespace
            
        # adjust scrollregion to capture all contents:
        grid_coords = self.boundary_info.bbox('all')
        if grid_coords is None:
            self.boundary_info.config(scrollregion = None)
        else:
            (x1, y1, x2, y2) = self.boundary_info.bbox('all')
            self.boundary_info.config(scrollregion = (x1, y1, x2, y2+15))
            # scroll to bottom of canvas:
            self.boundary_info.yview_moveto(1.0)


    # initiates propagation process:
    def propagate(self):
        # if propagation has already finished, reset:
        if info.prop_cell > 0 and info.prop_cell == len(info.shapes_list):
            # reset parameters and canvas and call self:
            self.sim_canvas.delete('all')
            info.prop_cell = 0
            info.shapes_list = []
            self.adjust_canvas_space()
            self.draw_canvas(self.sim_canvas)
            self.update()
            sleep(1)
            self.propagate()
        else:
            # en/dis -able propagate and pause buttons and disable back and next buttons:
            self.prop_button.config(state = tk.DISABLED)
            self.pause_prop_button.config(state = tk.NORMAL)
            self.back_button.config(state = tk.DISABLED)
            self.next_button.config(state = tk.DISABLED)

            # make list of colors:
            cols = []
            for x in range(0, 100):
                cols.append(self.hex_color_code(x, 0, 99, 'rainbow'))

            # if no propagation has occurred:
            if len(info.shapes_list) == 0:
                # delete shape:
                self.sim_canvas.delete('shape')
                # clear shape_IDs list:
                info.shape_IDs = {}
                # add initial shape:
                pts_canv = [[self.convert_x_to_grid(pt[0]), self.convert_y_to_grid(pt[1])] for pt in info.vertices]
                shape = self.sim_canvas.create_polygon(pts_canv, fill = cols[0], outline = info.canvas_col, tags = ('0'))
                info.shape_IDs[0] = shape
                self.update()
                # initialize:
                info.shapes_list = [[0.0, 0.0, 0.0]]
                info.neighbors_list = []
                info.rotation_vertices = {}
                info.rotation_vertices[0.0] = info.vertices
                info.rotation_centers = {}
                info.rotation_centers[0.0] = info.neighbors
            
            # fill boundary:
            info.prop_status = 'propagating'
            while info.prop_cell < len(info.shapes_list) and info.prop_status == 'propagating':
                x_cen = info.shapes_list[info.prop_cell][0]
                y_cen = info.shapes_list[info.prop_cell][1]
                theta = info.shapes_list[info.prop_cell][2]
                
                # add onto rotation_centers if necessary:
                if theta not in info.rotation_centers:
                    new_centers = []
                    for n in info.neighbors:
                        new_centers.append(self.rotate_point([n[0], n[1]], [0, 0], theta) + [(theta+n[2])%360])
                    info.rotation_centers[theta] = new_centers
                    
                # determine neighbors, and add new shape(s) if necessary:
                neighbors = []
                for n in info.rotation_centers[theta]:
                    neighbor = [round(x_cen + n[0], 10), round(y_cen + n[1], 10), n[2]]
                    
                    # add onto rotation_vertices if necessary:
                    if n[2] not in info.rotation_vertices:
                        new_vertices = []
                        for v in info.vertices:
                            new_vertices.append(self.rotate_point(v, [0, 0], n[2]))
                        info.rotation_vertices[n[2]] = new_vertices
                        
                    # if neighbor is already in shapes_list, add this as neighbor: 
                    if neighbor in info.shapes_list:
                        neighbors.append(info.shapes_list.index(neighbor))
                        
                    # else this is new shape:
                    else:
                        # compute vertices of new shape:
                        shape_pts = []
                        for v in info.rotation_vertices[n[2]]:
                            shape_pts.append([neighbor[0]+v[0], neighbor[1]+v[1]])
                        # check if shape is within boundary:
                        if self.poly_in_bounds(shape_pts, info.boundary, info.inverse_boundary):
                            info.shapes_list.append(neighbor)
                            idx = len(info.shapes_list)-1
                            neighbors.append(idx)
                            # add new shape on canvas:
                            pts_canv = [[self.convert_x_to_grid(v[0]), self.convert_y_to_grid(v[1])] for v in shape_pts]
                            new_shape = self.sim_canvas.create_polygon(pts_canv, fill = cols[idx%100], outline = info.canvas_col, tags = (str(idx)))
                            info.shape_IDs[idx] = new_shape
                            self.update()
                            # update note with number of total shapes for multiples of 100:
                            if len(info.shapes_list)%100 == 0:
                                self.total_cells_label.config(text = 'Total shapes: ' + str(len(info.shapes_list)))

                        # else if outside boundary, add None as neighbor:
                        else:
                            neighbors.append(None)
                info.neighbors_list.append(neighbors)

                # increment:
                info.prop_cell = info.prop_cell + 1

            # update number of total cells:
            if info.num_cells != len(info.shapes_list):
                self.manage_data(['clear sim'])
            info.num_cells = len(info.shapes_list)

            # update note with final number of total shapes:
            self.total_cells_label.config(text = 'Total shapes: ' + str(info.num_cells))

            # enable back and next buttons, set prop_status to 'paused', and en/dis -able propagate and pause buttons:
            self.back_button.config(state = tk.NORMAL)
            self.next_button.config(state = tk.NORMAL)
            info.prop_status = 'paused'
            self.prop_button.config(state = tk.NORMAL)
            self.pause_prop_button.config(state = tk.DISABLED)


    # pauses propagation process:
    def pause_propagation(self):
        info.prop_status = 'paused'
        # update total number of cells:
        self.total_cells_label.config(text = 'Total shapes: ' + str(len(info.shapes_list)))
        # enable back and next buttons:
        self.back_button.config(state = tk.NORMAL)
        self.next_button.config(state = tk.NORMAL)


    ####### GEOMETRY FUNCTIONS #######


    # rotates pt counterclockwise about anchor_pt by theta degrees:
    def rotate_point(self, pt, anchor_pt, theta):
        x = pt[0]-anchor_pt[0]
        y = pt[1]-anchor_pt[1]
        theta = radians(theta)
        new_x = round(anchor_pt[0] + x*cos(theta)-y*sin(theta), 10)
        new_y = round(anchor_pt[1] + x*sin(theta)+y*cos(theta), 10)

        return [new_x, new_y]


    # checks whether segments seg1 and seg2 intersect: 
    def segments_intersect(self, seg1, seg2):
        # check if both segs are vertical:
        if seg1[0][0] == seg1[1][0] and seg2[0][0] == seg2[1][0]:
            # check if segs have same x values:
            if seg1[0][0] == seg2[0][0]:
                # check if segs are on same line, but with no intx:
                if max(seg1[0][1], seg1[1][1]) < min(seg2[0][1], seg2[1][1]) or max(seg2[0][1], seg2[1][1]) < min(seg1[0][1], seg1[1][1]):
                    intx = []
                # else segs have single intx or are coincident:
                else:
                    ys = sorted([seg1[0][1], seg1[1][1], seg2[0][1], seg2[1][1]])
                    # if segs have single intx:
                    if ys[1] == ys[2]:
                        intx = [[seg1[0][0], ys[1]]]
                    # else segs are coincident:
                    else:
                        intx = [[seg1[0][0], ys[1]], [seg1[0][0], ys[2]]] 
            # else segs have no intx:
            else:
                intx = []

        # else check if only seg1 is vertical:
        elif seg1[0][0] == seg1[1][0]:
            x_intx = seg1[0][0]
            # check if x coordinates of seg2 include x coordinate of seg1:
            if min(seg2[0][0], seg2[1][0]) <= x_intx and x_intx <= max(seg2[0][0], seg2[1][0]):
                m2 = (seg2[0][1]-seg2[1][1])/(seg2[0][0]-seg2[1][0])
                b2 = seg2[0][1]-m2*seg2[0][0]
                y_intx = m2*x_intx + b2
                if y_intx >= min(seg1[0][1], seg1[1][1]) and y_intx <= max(seg1[0][1], seg1[1][1]):
                    intx = [[x_intx, y_intx]]
                else:
                    intx = []
            # else there is no intx:
            else:
                intx = []

        # else check if only seg2 is vertical:
        elif seg2[0][0] == seg2[1][0]:
            x_intx = seg2[0][0]
            # check if x coordinates of seg1 include x coordinate of seg2:
            if min(seg1[0][0], seg1[1][0]) <= x_intx and x_intx <= max(seg1[0][0], seg1[1][0]):
                m1 = (seg1[0][1]-seg1[1][1])/(seg1[0][0]-seg1[1][0])
                b1 = seg1[0][1]-m1*seg1[0][0]
                y_intx = m1*x_intx + b1
                if y_intx >= min(seg2[0][1], seg2[1][1]) and y_intx <= max(seg2[0][1], seg2[1][1]):
                    intx = [[x_intx, y_intx]]
                else:
                    intx = []
            # else there is no intx:
            else:
                intx = []

        # else check if oblique and/or horizontal lines intersect:
        else:
            m1 = (seg1[0][1]-seg1[1][1])/(seg1[0][0]-seg1[1][0])
            m2 = (seg2[0][1]-seg2[1][1])/(seg2[0][0]-seg2[1][0])
            b1 = seg1[0][1]-m1*seg1[0][0]
            b2 = seg2[0][1]-m2*seg2[0][0]
            # check if segs are parallel or coincident (with or without intx):
            if m1 == m2:
                # check if segs are coincident:
                if b1 == b2:
                    # check if segs are without intx:
                    if max(seg1[0][0], seg1[1][0]) < min(seg2[0][0], seg2[1][0]) or max(seg2[0][0], seg2[1][0]) < min(seg1[0][0], seg1[1][0]):
                        intx = []
                    # else segs are coincident:
                    else:
                        xs = sorted([seg1[0][0], seg1[1][0], seg2[0][0], seg2[1][0]])
                        intx = [[xs[1], m1*xs[1]+b1], [xs[2], m1*xs[2]+b1]]
                # else segs are parallel without intx:
                else:
                    intx = []

            # else segs have a single intx or none:
            else:
                x_intx = (b2-b1)/(m1-m2)
                # check if x_intx is within x range for each seg:
                if x_intx >= min(seg1[0][0], seg1[1][0]) and x_intx <= max(seg1[0][0], seg1[1][0]) and x_intx >= min(seg2[0][0], seg2[1][0]) and x_intx <= max(seg2[0][0], seg2[1][0]):
                    y_intx = m1*x_intx+b1
                    intx = [[x_intx, y_intx]]
                else:
                    intx = []

        # round intersection points for safety:
        intx = [[round(ix[0], 10), round(ix[1], 10)] for ix in intx]

        return intx


    # tests whether a point pt overlaps a segment seg:
    def point_on_segment(self, pt, seg):
        # check if seg is vertical: 
        if seg[0][0] == seg[1][0]:
            # check if pt is on vertical seg:
            if pt[0] == seg[0][0] and pt[1] >= min(seg[0][1], seg[1][1]) and pt[1] <= max(seg[0][1], seg[1][1]):
                on_seg = True
            else:
                on_seg = False
        # else seg is not vertical:
        else:
            # pt must be within x and y coordinates of seg:
            if pt[0] >= min(seg[0][0], seg[1][0]) and pt[0] <= max(seg[0][0], seg[1][0]) and pt[1] >= min(seg[0][1], seg[1][1]) and pt[1] <= max(seg[0][1], seg[1][1]):
                m = round((seg[1][1]-seg[0][1])/(seg[1][0]-seg[0][0]), 10)
                b = round(seg[0][1]-m*seg[0][0], 10)
                # pt must be on seg:
                if pt[1] == round(m*pt[0]+b, 10): # round for safety
                    on_seg = True
                else:
                    on_seg = False
            # else pt is not on seg:
            else:
                on_seg = False

        return on_seg


    # checks whether point pt intersects with any segment in polygon poly:
    def point_on_boundary(self, pt, poly):
        n = len(poly)
        if any(self.point_on_segment(pt, [poly[s], poly[(s+1)%n]]) for s in range(0, n)):
            return True
        else:
            return False


    # checks whether a point pt is inside or on boundary of polygon poly:
    def point_in_poly(self, pt, poly):
        # check whether pt is on boundary of poly:
        if self.point_on_boundary(pt, poly):
            inside = True
        else:
            n = len(poly)
            # find a point outside of the polygon [x_out, y_out] that forms a segment with point [x, y]
            # that does not intersect any vertices of polygon:
            x_out = max(pt[0], max([p[0] for p in poly])) + 1
            y_out = 0
            intx_vertex = True
            while intx_vertex:
                seg = [pt, [x_out, y_out]]
                intx_vertex = False
                v = 0
                while not intx_vertex and v < n:
                    if self.point_on_segment(poly[v], seg):
                        intx_vertex = True
                    else:
                        v = v + 1
                if intx_vertex:
                    y_out = y_out + 1
            # find number of intersections with polygon of segment from [x, y] to [x_out, y_out]:
            intersections = []
            for s in range(0, n):
                side = [poly[s], poly[(s+1)%n]]
                intx = self.segments_intersect(seg, side)
                intersections = intersections + [ix for ix in intx if ix not in intersections]
            # if number of intersections is odd, point is inside polygon; else point is outside polygon:
            if len(intersections)%2 == 1:
                inside = True
            else:
                inside = False

        return inside


    # tests whether a set of points poly is a polygon:
    #   poly must have 3+ points
    #   no points may be same
    #   segments may not be overlapping
    #   polygon may not intersect itself other than at endpoints:
    def is_polygon(self, poly):
        result = True

        n = len(poly)
        # check whether points are collinear:
        if result:
            if all(poly[0][0] == pt[0] for pt in poly):
                result = False
            else:
                min_x = min([pt[0] for pt in poly])
                min_pt = [pt for pt in poly if pt[0] == min_x][0]
                max_x = max([pt[0] for pt in poly])
                max_pt = [pt for pt in poly if pt[0] == max_x][0]
                if all(self.point_on_segment(pt, [min_pt, max_pt]) for pt in poly):
                    result = False

        # if points are not collinear, check whether segments of poly have collinear intersections or intersections not at an endpoint:
        if result:
            segs = [[[poly[k][0], poly[k][1]], [poly[(k+1)%n][0], poly[(k+1)%n][1]]] for k in range(0, n)]
            s1 = 0
            while result and s1 < n-1:
                s2 = s1 + 1
                while result and s2 < n:
                    intx = self.segments_intersect(segs[s1], segs[s2])
                    if len(intx) == 2 or len(intx) == 1 and intx[0] not in segs[s1] and intx[0] not in segs[s2]:
                        result = False
                    else:
                        s2 = s2 + 1
                s1 = s1 + 1
                
        return result


    # checks whether polygon poly_in is within polygon poly_out:
    def poly_in_poly(self, poly_in, poly_out):
        n_in = len(poly_in)
        n_out = len(poly_out)
        # all vertices of poly_in must be on the boundary of or within poly_out:
        within = True
        v = 0
        while within and v < n_in:
            if self.point_on_boundary(poly_in[v], poly_out) or self.point_in_poly(poly_in[v], poly_out):
                v = v + 1
            else:
                within = False
        # list intx of each side of poly_in with all sides of poly_out, sort,
        #   and determine if midpoints between intx are on boundary of or within poly_out:
        s_in = 0
        while within and s_in < n_in:
            seg_in = [[poly_in[s_in][0], poly_in[s_in][1]], [poly_in[(s_in+1)%n_in][0], poly_in[(s_in+1)%n_in][1]]]
            intx = []
            for s_out in range(0, n_out):
                seg_out = [[poly_out[s_out][0], poly_out[s_out][1]], [poly_out[(s_out+1)%n_out][0], poly_out[(s_out+1)%n_out][1]]]
                new_intx = self.segments_intersect(seg_in, seg_out)
                intx = intx + [ix for ix in new_intx if ix not in intx]
            if len(intx) >= 2:
                intx = sorted(intx)
                i = 0
                while within and i < len(intx)-1:
                    x_mid = round((intx[i][0]+intx[i+1][0])/2, 10) # round for safety
                    y_mid = round((intx[i][1]+intx[i+1][1])/2, 10) # round for safety
                    if self.point_on_boundary([x_mid, y_mid], poly_out) or self.point_in_poly([x_mid, y_mid], poly_out):
                        i = i + 1
                    else:
                        within = False
            s_in = s_in + 1

        return within


    # checks whether polygon poly1 shares area with polygon poly2:
    def poly_overlap_poly(self, poly1, poly2):
        # test if it is possible for polygons to overlap based on minimum and maximum coordinates:
        if (max([pt[0] for pt in poly1]) <= min([pt[0] for pt in poly2]) or
            min([pt[0] for pt in poly1]) >= max([pt[0] for pt in poly2]) or
            max([pt[1] for pt in poly1]) <= min([pt[1] for pt in poly2]) or
            min([pt[1] for pt in poly1]) >= max([pt[1] for pt in poly2])):
            overlap = False
        else:
            overlap = False
            n1 = len(poly1)
            n2 = len(poly2)
            # make lists of segments:
            segs1 = [[[poly1[k][0], poly1[k][1]], [poly1[(k+1)%n1][0], poly1[(k+1)%n1][1]]] for k in range(0, n1)]
            segs2 = [[[poly2[k][0], poly2[k][1]], [poly2[(k+1)%n2][0], poly2[(k+1)%n2][1]]] for k in range(0, n2)]
            # check if either polygon has a point that is inside of other polygon and not on boundary (indicates overlap):
            if not overlap:
                # poly1:
                v = 0
                while not overlap and v < n1:
                    if not self.point_on_boundary(poly1[v], poly2) and self.point_in_poly(poly1[v], poly2):
                        overlap = True
                    else:
                        v = v + 1
                # poly2:
                v = 0
                while not overlap and v < n2:
                    if not self.point_on_boundary(poly2[v], poly1) and self.point_in_poly(poly2[v], poly1):
                        overlap = True
                    else:
                        v = v + 1
            
            # if overlap still possible, check if either polygon has a segment with multiple intersections with other polygon,
            # and check if midpoint(s) between intersections are within other polygon:
            intx1 = {k : [] for k in range(0, n1)}
            intx2 = {k : [] for k in range(0, n2)}
            s1 = 0
            while not overlap and s1 < n1:
                # find all non-coincident intersection points of poly1 segment s1 with all poly2 segments:
                for s2 in range(0, n2):
                    intx = self.segments_intersect(segs1[s1], segs2[s2])
                    if len(intx) == 1:
                        intx1[s1] = intx1[s1] + [ix for ix in intx if ix not in intx1[s1]]
                        intx2[s2] = intx2[s2] + [ix for ix in intx if ix not in intx2[s2]]
                # sort intersection points:
                intx1 = {k : sorted(intx1[k]) for k in intx1}
                intx2 = {k : sorted(intx2[k]) for k in intx2}
                # determine if any midpoint between consecutive intersection points on poly1 segment s1 overlaps poly2:
                m = 0
                while not overlap and m < len(intx1[s1])-1:
                    x_mid = (intx1[s1][m][0] + intx1[s1][m+1][0])/2
                    y_mid = (intx1[s1][m][1] + intx1[s1][m+1][1])/2
                    if not self.point_on_boundary([x_mid, y_mid], poly2) and self.point_in_poly([x_mid, y_mid], poly2):
                        overlap = True
                    else:
                        m = m + 1
                s1 = s1 + 1
            s2 = 0
            while not overlap and s2 < n2:
                # determine if any midpoint between consecutive intersection points on poly2 segment s2 overlaps poly1:
                m = 0
                while not overlap and m < len(intx2[s2])-1:
                    x_mid = (intx2[s2][m][0] + intx2[s2][m+1][0])/2
                    y_mid = (intx2[s2][m][1] + intx2[s2][m+1][1])/2
                    if not self.point_on_boundary([x_mid, y_mid], poly1) and self.point_in_poly([x_mid, y_mid], poly1):
                        overlap = True
                    else:
                        m = m + 1
                s2 = s2 + 1

        return overlap


    # tests whether a polygon poly in inside at least one boundary and does not overlap any inverse boundaries:
    def poly_in_bounds(self, poly, boundary, inverse_boundary):
        # polygon must be inside at least one boundary and must not overlap any inverse_boundaries:
        if any(self.poly_in_poly(poly, b) for b in boundary) and not any(self.poly_overlap_poly(poly, b) for b in inverse_boundary):
            return True
        else:
            return False


    ####### STATE DIAGRAM FUNCTIONS #######
    

    # triggered by double-click on state_canvas:
    def add_state(self, event):
        x = 10*round(event.x/10)
        y = 10*round(event.y/10)
        # erase previous + sign and draw new one at location of double-click:
        self.state_canvas.delete('+')
        self.state_canvas.create_text(x, y, text = '+', font = ('Courier 14'), fill = 'red', tags = ('+'))
        # remember coordinates of double-click:
        info.curr_state_coords = [x, y]
        # change edit_state to '':
        info.edit_state = ''
        # activate and clear inputs:
        self.name_entry.config(state = tk.NORMAL)
        self.name_entry.delete(0, 'end')
        self.name_entry.focus_set()
        self.state_color.set('Select a color')
        # change grid_mode:
        info.grid_mode = 'add_state'
        self.set_grid_mode()


    # triggers when 'edit' text of a state is clicked on state_canvas and changes grid_mode to 'add_state':
    def edit_state(self, event):
        # get state to edit:
        state = self.state_canvas.gettags(self.state_canvas.find_withtag('current')[0])[0]
        info.edit_state = state
        # change grid_mode:
        info.grid_mode = 'add_state'
        self.set_grid_mode()
        # populate state information:
        self.name_entry.delete(0, 'end')
        self.name_entry.insert(0, state)
        self.state_color.set(info.states[state])
        # disable name_entry:
        self.name_entry.config(state = tk.DISABLED)


    # triggered by clicking 'Add state transition' button:
    def add_trans(self):
        if len(info.states) == 0:
            self.note.config(text = 'Add at least one state by double-clicking on canvas before adding transition between states.')
        else:
            # change edit_trans to '':
            info.edit_trans = ''
            # activate and clear inputs:
            self.init_menu.config(state = tk.NORMAL)
            self.final_menu.config(state = tk.NORMAL)
            self.init_state.set('Select an initial state')
            self.final_state.set('Select a final state')
            self.init_menu['menu'].delete(0, 'end')
            self.final_menu['menu'].delete(0, 'end')
            for state in info.states:
                self.init_menu['menu'].add_command(label = state, command = tk._setit(self.init_state, state))
                self.final_menu['menu'].add_command(label = state, command = tk._setit(self.final_state, state))
            self.expr_entry.delete(0, 'end')
            # change grid_mode:
            info.grid_mode = 'add_trans'
            self.set_grid_mode()


    # triggers when transition arrow is clicked on state_canvas and changes grid_mode to add_trans:
    def edit_trans(self, event):
        # get trans to edit:
        tags = self.state_canvas.gettags(self.state_canvas.find_withtag('current')[0])
        init_state = tags[0]
        final_state = tags[1]
        info.edit_trans = (init_state, final_state)
        # change grid_mode:
        info.grid_mode = 'add_trans'
        self.set_grid_mode()
        # populate trans information:
        self.init_state.set(init_state)
        self.final_state.set(final_state)
        self.expr_entry.delete(0, 'end')
        if info.trans[init_state][final_state] is not None:
            self.expr_entry.insert(0, info.trans[init_state][final_state])
        # disable init_menu and final_menu:
        self.init_menu.config(state = tk.DISABLED)
        self.final_menu.config(state = tk.DISABLED)


    # triggered by 'Add cell property' button:
    def add_prop(self):
        # change edit_prop to '':
        info.edit_prop = ''
        # activate and clear inputs:
        self.name_entry.config(state = tk.NORMAL)
        self.name_entry.delete(0, 'end')
        # change grid_mode:
        info.grid_mode = 'add_property'
        self.set_grid_mode()
        # erase note:
        self.note.config(text = '')


    # triggers when property is clicked on grid_info canvas in grid_mode 'state' and changes grid_mode to add_property:
    def edit_prop(self, event):
        # get property to edit:
        prop = self.grid_info.gettags(self.grid_info.find_withtag('current')[0])[0]
        info.edit_prop = prop
        # change grid_mode:
        info.grid_mode = 'add_property'
        self.set_grid_mode()
        # populate name_entry:
        self.name_entry.delete(0, 'end')
        self.name_entry.insert(0, prop)
        # disable name_entry:
        self.name_entry.config(state = tk.DISABLED)
        # populate property information:
        for state in info.states:
            if state != ' ':
                init_val = info.init_props[state][prop]
                if init_val is not None:
                    self.property_vals[state]['init'].insert(0, init_val)
                delta_val = info.delta_props[state][prop]
                if delta_val is not None:
                    self.property_vals[state]['delta'].insert(0, delta_val)
        for t0 in info.trans:
            for tf in info.trans[t0]:
                trans_val = info.trans_props[(t0, tf)][prop]
                if trans_val is not None:
                    self.property_vals[(t0, tf)].insert(0, trans_val)


    # triggers when the position of a state is being adjusted on state_canvas (when state is initially clicked):
    def click_adjust_state(self, event):
        # record current position of state label:
        info.adjust_state = self.state_canvas.gettags(self.state_canvas.find_withtag('current')[0])[0]
        info.adjust_state_xy = info.state_coords[info.adjust_state]
        # delete transitions to or from this state:
        IDs = self.state_canvas.find_withtag(info.adjust_state)
        for ID in IDs:
            tags = self.state_canvas.gettags(ID)
            if 'trans' in tags:
                self.state_canvas.delete(ID)
        # add binding to state_canvas:
        self.state_canvas.bind('<Motion>', self.adjust_state)
        self.state_canvas.bind('<ButtonRelease-1>', self.unclick_adjust_state)
        self.state_canvas.bind('<Leave>', self.unclick_adjust_state)


    # triggers when the position of a state is being adjusted on state_canvas (when state is being moved):
    def adjust_state(self, event):
        # move state:
        new_xy = [event.x, event.y]
        if new_xy != info.adjust_state_xy:
            self.state_canvas.move(info.adjust_state, new_xy[0]-info.adjust_state_xy[0], new_xy[1]-info.adjust_state_xy[1])
            # update adjust_state_xy:
            info.adjust_state_xy = new_xy


    # triggers when the position of a state is finalized on state canvas (when state is unclicked or mouse leaves state_canvas):
    def unclick_adjust_state(self, event):
        # update state_coords:
        info.state_coords[info.adjust_state] = [10*round(info.adjust_state_xy[0]/10), 10*round(info.adjust_state_xy[1]/10)]
        # remove binding from state_canvas:
        self.state_canvas.unbind('<Motion>')
        self.state_canvas.unbind('<ButtonRelease-1>')
        self.state_canvas.unbind('<Leave>')
        # redraw state_canvas:
        self.draw_state_canvas()
        # reset adjust_state variables:
        info.adjust_state = None
        info.adjust_state_xy = None


    # opens a functions_page class instance:
    def view_fxs(self):
        # open summary page window:
        window = functions_page(self)
        window.grab_set()


    # adds a state, transition, or property to diagram on state_canvas and updates data:
    def diagram_add(self):
        problem = False
        # get name:
        if info.grid_mode in ['add_state', 'add_property']:
            name_entry = self.name_entry.get().strip()
            if info.edit_state == '' and info.edit_prop == '':
                if len(name_entry) == 0:
                    problem = True
                    self.note.config(text = 'Enter a name for new state.')
                elif len(name_entry) > info.max_state_name_chars:
                    problem = True
                    self.note.config(text = 'Names may not exceed ' + str(info.max_state_name_chars) + ' characters in length.')
                elif not name_entry[0].isalpha():
                    problem = True
                    self.note.config(text = 'Name must begin with a letter.')
                elif not all(x.isdigit() or x.isalpha() or x == '_' for x in name_entry):
                    problem = True
                    self.note.config(text = 'Name must consist of only letters, numbers, and underscore characters.')
                elif name_entry in info.states_list or name_entry in info.props_list:
                    problem = True
                    self.note.config(text = 'States and properties must have unique names.')
                elif any(k in name_entry for k in info.reserved_keywords):
                    problem = True
                    self.note.config(text = 'State and property names may not contain any reserved keywords.')
                elif name_entry[0] == 'N' and len(name_entry) >= 2 and name_entry[1:].isdigit():
                    problem = True
                    self.note.config(text = 'Invalid state or property name.')

        # get color:
        if not problem and info.grid_mode == 'add_state':
            state_color = self.state_color.get()
            if state_color == 'Select a color':
                problem = True
                self.note.config(text = 'Select a color.')

        # get initial and final states:
        if not problem and info.grid_mode == 'add_trans':
            init_state = self.init_state.get()
            if init_state == 'Select an initial state':
                problem = True
                self.note.config(text = 'Select the initial state from which shapes will transition.')
        if not problem and info.grid_mode == 'add_trans':
            final_state = self.final_state.get()
            if final_state == 'Select a final state':
                problem = True
                self.note.config(text = 'Select the final state to which shapes will transition.')
        if not problem and info.grid_mode == 'add_trans':
            if info.edit_trans == '' and init_state in info.trans and final_state in info.trans[init_state]:
                problem = True
                self.note.config(text = 'Transition from state <' + init_state + '> to state <' + final_state + '> has already been assigned. ' \
                                 'To edit transition, click on transition arrow on diagram.')

        # get transition expression entry:
        if not problem and info.grid_mode == 'add_trans':
            expr_entry = self.expr_entry.get().strip()
            if len(expr_entry) == 0:
                expr_entry = None
            else:
                expr_entry = self.add_multiplication_signs(expr_entry)

        # get property information:
        if not problem and info.grid_mode == 'add_property':
            state_list = [s for s in info.states if s != ' ']
            prop_entries = {s : {} for s in state_list}
            
            # init entries:
            s = 0
            while not problem and s < len(state_list):
                state = state_list[s]
                entry = self.property_vals[state]['init'].get().strip()
                if len(entry) == 0:
                    entry = None
                else:
                    # check that expressions for initial property values do not contain names of other properties:
                    matches = re.findall('([a-zA-Z]+[0-9a-zA-Z_]*)', entry)
                    matches = list(set(matches))
                    if any(m in matches for m in info.props_list):
                        problem = True
                        self.note.config(text = 'Error in initial property value of state <' + state + '>: ' \
                                         'property values may not be used to define initial property values.')
                if not problem:
                    # add to data:
                    prop_entries[state]['init'] = self.add_multiplication_signs(entry)
                    s = s + 1
                    
            # delta entries:
            s = 0
            while not problem and s < len(state_list):
                state = state_list[s]
                entry = self.property_vals[state]['delta'].get().strip()
                if len(entry) == 0:
                    entry = None
                prop_entries[state]['delta'] = self.add_multiplication_signs(entry)
                s = s + 1

            # trans entries:
            if not problem:
                for state_init in info.trans:
                    for state_final in info.trans[state_init]:
                        trans = (state_init, state_final)
                        entry = self.property_vals[trans].get().strip()
                        if len(entry) == 0:
                            entry = None
                        prop_entries[trans] = self.add_multiplication_signs(entry)
                        

        if not problem:
            if info.grid_mode == 'add_state':
                # delete temporary state:
                if ' ' in info.states:
                    info.states.pop(' ')
                # add to variables or amend variables:
                # if new state: add to state_coords, states, init_props, and delta_props:
                if info.edit_state == '':
                    info.states_list.append(name_entry)
                    info.state_coords[name_entry] = info.curr_state_coords
                    info.states[name_entry] = state_color
                    info.init_props[name_entry] = {}
                    info.delta_props[name_entry] = {}
                    for prop in info.props_list:
                        info.init_props[name_entry][prop] = None
                        info.delta_props[name_entry][prop] = None
                    self.manage_data(['edit initial states'])
                # else if not new state, edit color:
                else:
                    info.states[name_entry] = state_color
                    info.edit_state = ''
                    self.manage_data(['clear sim_colors'])
                # draw state_canvas:
                self.draw_state_canvas()

            elif info.grid_mode == 'add_trans':
                # if new trans, add to trans and trans_props:
                if info.edit_trans == '':
                    if init_state not in info.trans:
                        info.trans[init_state] = {}
                    info.trans[init_state][final_state] = expr_entry
                    info.trans_props[(init_state, final_state)] = {p : None for p in info.props_list}
                # else if not new trans, edit expression:
                else:
                    info.trans[init_state][final_state] = expr_entry
                    info.edit_trans = ''
                self.manage_data(['params changed', 'clear sim'])
                # draw state_canvas:
                self.draw_state_canvas()

            elif info.grid_mode == 'add_property':
                # add to values:
                if info.edit_prop == '':
                    info.props_list.append(name_entry)
                for state in info.states:
                    if state != ' ':
                        info.init_props[state][name_entry] = prop_entries[state]['init']
                        info.delta_props[state][name_entry] = prop_entries[state]['delta']
                for t0 in info.trans:
                    for tf in info.trans[t0]:
                        info.trans_props[(t0, tf)][name_entry] = prop_entries[(t0, tf)]
                info.edit_prop = ''
                self.manage_data(['params changed', 'clear sim'])
                # draw grid_info:
                self.write_grid_info()

            # clear note:
            self.note.config(text = '')
            # adjust grid_mode:
            info.grid_mode = 'state'
            # call set_grid_mode:
            self.set_grid_mode()
    

    # adds multiplication signs where necessary to expressions:
    def add_multiplication_signs(self, entry):
        if entry is not None:
            # ')('  ->  ')*('
            entry = re.sub('\)\s*\(', ')*(', entry)
                           
            # ')<keyword>'  ->  ')*<keyword>'
            for w in info.reserved_keywords:
                if w in entry:
                    matches = re.findall('\)\s*' + w, entry)
                    for match in matches:
                        entry = entry.replace(match, ')*' + w)

        return entry


    # deletes a state, transition, or property from simulation:
    def diagram_delete(self):
        # deleting a state:
        if info.grid_mode == 'add_state':
            if info.edit_state == '':
                self.diagram_cancel()
            else:
                info.state_coords.pop(info.edit_state)
                info.states.pop(info.edit_state)
                info.states_list.remove(info.edit_state)
                if len(info.states) == 0:
                    info.states[' '] = None

                if info.edit_state in info.trans:
                    info.trans.pop(info.edit_state)
                for init_state in info.trans:
                    if info.edit_state in info.trans[init_state]:
                        info.trans[init_state].pop(info.edit_state)
                info.trans = {init_state : info.trans[init_state] for init_state in info.trans if len(info.trans[init_state]) > 0}
                info.trans_props = {t : info.trans_props[t] for t in info.trans_props if info.edit_state not in t}
                info.init_props.pop(info.edit_state)
                info.delta_props.pop(info.edit_state)
                self.manage_data(['edit initial states'])
                # reset edit_state to '':
                info.edit_state = ''
                # erase inputs:
                self.name_entry.delete(0, 'end')
                self.state_color.set('Select a color')
                # delete properties and rewrite grid_info if no states remain:
                if ' ' in info.states:
                    info.props_list = []
                    info.init_props = {}
                    info.trans_props = {}
                    info.delta_props = {}
                        
        elif info.grid_mode == 'add_trans':
            if info.edit_trans == '':
                self.diagram_cancel()
            else:
                init_state, final_state = info.edit_trans
                info.trans[init_state].pop(final_state)
                if len(info.trans[init_state]) == 0:
                    info.trans.pop(init_state)                
                info.trans_props.pop(info.edit_trans)
                self.manage_data(['params changed', 'clear sim'])
                # reset edit_trans to '':
                info.edit_trans = ''
                # erase inputs:
                self.init_state.set('Select an initial state')
                self.final_state.set('Select a final state')
                self.expr_entry.delete(0, 'end')
        
        elif info.grid_mode == 'add_property':
            if info.edit_prop == '':
                self.diagram_cancel()
            else:
                info.props_list.remove(info.edit_prop)
                for state in info.states:
                    info.init_props[state].pop(info.edit_prop)
                    info.delta_props[state].pop(info.edit_prop)
                for t in info.trans_props:
                    info.trans_props[t].pop(info.edit_prop)
                self.manage_data(['params changed', 'clear sim'])
                # reset edit_prop to '':
                info.edit_prop = ''
                # erase inputs:
                self.name_entry.delete(0, 'end')
                    
        # draw state_canvas:
        self.draw_state_canvas()
        # adjust grid_mode:
        info.grid_mode = 'state'
        # call set_grid_mode:
        self.set_grid_mode()


    # changes grid_mode from add_state, add_trans, or add_prop to 'state':
    def diagram_cancel(self):
        self.state_canvas.delete('+')
        info.edit_state = ''
        info.edit_trans = ''
        info.edit_prop = ''
        info.grid_mode = 'state'
        self.set_grid_mode()


    # draws the state_canvas:
    def draw_state_canvas(self):
        # erase canvas:
        self.state_canvas.delete('all')

        # draw grid:
        for k in range(20, info.canvas_dim+20, 20):
            self.state_canvas.create_line(0, k, info.canvas_dim+20, k, fill = info.graph_col, width = 1, dash = (1,1))
            self.state_canvas.create_line(k, 0, k, info.canvas_dim+20, fill = info.graph_col, width = 1, dash = (1,1))
        
        # draw states, and remember state coordinates:
        box_coords = {}
        for state in info.state_coords:
            x = info.state_coords[state][0]
            y = info.state_coords[state][1]
            # name of state:
            label = self.state_canvas.create_text(x, y, text = state, font = ('Courier 16'), activefill = 'red', tags = (state))
            self.state_canvas.tag_bind(label, '<Button-1>', self.click_adjust_state)
            # edit:
            edit = self.state_canvas.create_text(x, y+20, text = '[edit]', font = ('Courier 12'), activefill = 'red', tags = (state))
            self.state_canvas.tag_bind(edit, '<Button-1>', self.edit_state)
            # box around state:
            coords = self.state_canvas.bbox(label)
            coords = [coords[0]-5, coords[1]-5, coords[2]+5, coords[3]+25]
            diff = coords[2]-coords[0]
            if diff < 75:
                coords[0] = coords[0]-(75-diff)/2
                coords[2] = coords[2]+(75-diff)/2
            rect = self.state_canvas.create_rectangle(coords[0], coords[1], coords[2], coords[3], fill = '', outline = info.states[state], activeoutline = 'red', width = 5, tags = (state))
            self.state_canvas.tag_bind(rect, '<Button-1>', self.click_adjust_state)
            box_coords[state] = coords

        # draw transitions:
        for init_state in info.trans:
            for final_state in info.trans[init_state]:
                # get color of transition:
                if info.trans[init_state][final_state] is None:
                    col = 'hotpink'
                else:
                    col = 'black'
                # for self transitions:
                if init_state == final_state:
                    x1 = info.state_coords[init_state][0] - 15
                    y1 = box_coords[init_state][1] - 32
                    x2 = info.state_coords[init_state][0] + 15
                    y2 = box_coords[init_state][1] - 2
                    transition = self.state_canvas.create_oval(x1, y1, x2, y2, outline = col, activeoutline = 'red', width = 4, tags = (init_state, final_state, 'trans'))
                    self.state_canvas.tag_bind(transition, '<Button-1>', self.edit_trans)
                # for transitions between different states:
                else:
                    diff_x = info.state_coords[final_state][0] - info.state_coords[init_state][0]
                    diff_y = info.state_coords[final_state][1] - info.state_coords[init_state][1]
                    if abs(diff_x) >= abs(diff_y):
                        # right:
                        if diff_x >= 0:
                            x1 = box_coords[init_state][2] + 5
                            x2 = box_coords[final_state][0] - 5
                            y1 = info.state_coords[init_state][1]
                            y2 = info.state_coords[final_state][1]
                        # left:
                        else:
                            x1 = box_coords[init_state][0] - 5
                            x2 = box_coords[final_state][2] + 5
                            y1 = info.state_coords[init_state][1] + 20
                            y2 = info.state_coords[final_state][1] + 20 
                    else:
                        x1 = box_coords[init_state][0] + (box_coords[init_state][2]-box_coords[init_state][0])/3
                        x2 = box_coords[final_state][0] + 2*(box_coords[final_state][2]-box_coords[final_state][0])/3
                        # down:
                        if diff_y >= 0:
                            x1 = info.state_coords[init_state][0] + 20
                            x2 = info.state_coords[final_state][0] + 20
                            y1 = box_coords[init_state][3] + 5
                            y2 = box_coords[final_state][1] - 5
                        # up:
                        else:
                            x1 = info.state_coords[init_state][0] - 20
                            x2 = info.state_coords[final_state][0] - 20
                            y1 = box_coords[init_state][1] - 5
                            y2 = box_coords[final_state][3] + 5
                    transition = self.state_canvas.create_line(x1, y1, x2, y2, fill = col, activefill = 'red', arrow = tk.LAST, width = 4, tags = (init_state, final_state, 'trans'))
                    self.state_canvas.tag_bind(transition, '<Button-1>', self.edit_trans)


    # checks user input for:
    #   number of ( and ) match
    #   all contiguous sequences of letters and numbers (beginning with a letter) are a reserved keyword, state name, or property name
    #   checks arguments of functions within expression for basic errors
    # called by function next when program is attempting to progress from state mode to initial mode
    def check_expression(self, expr):
        msg = ''
        
        if expr.count('(') != expr.count(')'):
            msg = 'Number of ( does not match number of ).'

        if len(msg) == 0:
            # remove spaces:
            expr = expr.replace(' ', '')

            # replace Nn expressions with '0':
            neighbor_exprs = list(set(re.findall('N\d+', expr)))
            for n in neighbor_exprs:
                expr = expr.replace(n, '0')

            # check that all contiguous sequences of letters and numbers (beginning with a letter) are a reserved keyword, state name, or property name:
            words = re.findall('[A-Za-z][A-Za-z0-9_]*', expr)
            w = 0
            while len(msg) == 0 and w < len(words):
                if words[w] not in info.reserved_keywords + info.states_list + info.props_list:
                    msg = 'term <' + words[w] + '> not recognized as reserved keyword, state name, or property name.'
                else:
                    w = w + 1

        if len(msg) == 0:
            # replace keywords with '0':
            for word in ['True', 'False', 'index', 'timestep', 'numshapes', 'self']:
                expr = expr.replace(word, '0')

        # find parentheses, check function arguments, and substitute plausible result until no functions remain:
        while len(msg) == 0 and '(' in expr:
            # find innermost sets of parentheses and function name if applicable:
            parens = re.findall('([a-z]*)\(([^()]*)\)', expr)
            parens = list(set(parens))
            p = 0
            while len(msg) == 0 and p < len(parens):
                # get function name:
                fx = parens[p][0]
                orig_arg = parens[p][1]
                
                # if there is no function name:
                if len(fx) == 0:
                    # if statement contains idx, nidx, or any state or property names, replace parentheses with brackets:
                    if 'idx' in orig_arg or 'nidx' in orig_arg or any(x in orig_arg for x in info.states_list) or any(x in orig_arg for x in info.props_list):
                        result = '[' + orig_arg + ']'
                    # else substitute 0:
                    else:
                        result = '0'
                    
                # else there is a function name:
                else:
                    # check number of arguments and make list of types of arguments:
                    args = orig_arg.split(',')
                    args = [arg for arg in args if len(arg) > 0]
                    if fx in ['floor', 'ceil', 'abs', 'sin', 'cos', 'ln', 'exp', 'prob', 'exists']:
                        if len(args) == 1:
                            arg_list = [(args[0], 'k')]
                        else:
                            msg = 'Function <' + fx + '> takes exactly 1 argument.'
                    elif fx in ['mod', 'log', 'round', 'unifrand', 'gaussrand']:
                        if len(args) == 2:
                            arg_list = [(args[0], 'k'), (args[1], 'k')]
                        else:
                            msg = 'Function <' + fx + '> takes exactly 2 arguments.'    
                    elif fx in ['min', 'max', 'mean']:
                        if len(args) >= 1:
                            arg_list = [(arg, 'k') for arg in args]
                        else:
                            msg = 'Function <' + fx + '> takes at least 1 argument.'
                    elif fx in ['not', 'xpos', 'ypos']:
                        if len(args) == 1:
                            arg_list = [(args[0], 'k')]
                        elif len(args) == 2:
                            arg_list = [(args[0], 'k'), (args[1], 'def')]
                        else:
                            msg = 'Function <' + fx + '> takes 1 argument and an optional default value argument.'
                    elif fx == 'instate':
                        if 2 <= len(args) and len(args) <= 3:
                            arg_list = [(args[0], 'k'), (args[1], 's')]
                            if len(args) == 3:
                                arg_list.append((args[2], 'def'))
                        else:
                            msg = 'Function <' + fx + '> takes a shape argument, state argument, and an optional default value argument.'
                    elif fx == 'val':
                        if 2 <= len(args) and len(args) <= 3:
                            arg_list = [(args[0], 'k'), (args[1], 'p')]
                            if len(args) == 3:
                                arg_list.append((args[2], 'def'))
                        else:
                            msg = 'Function <' + fx + '> takes a shape argument, property argument, and an optional default value argument.'
                    elif fx in ['ncount', 'tcount']:
                        if len(args) <= 1:
                            arg_list = []
                            if len(args) == 1:
                                arg_list.append((args[0], 'con'))
                        else:
                            msg = 'Function <' + fx + '> takes either 0 arguments or 1 conditions argument.'
                    elif fx in ['nrand', 'trand']:
                        if len(args) <= 2:
                            arg_list = []
                            if len(args) >= 1:
                                arg_list.append((args[0], 'con'))
                            if len(args) == 2:
                                arg_list.append((args[1], 'def'))
                        else:
                            msg = 'Function <' + fx + '> takes 0 arguments, 1 conditions arguments, or 1 conditions argument and 1 default value argument.'
                    elif fx in ['nsamp', 'tsamp', 'nmin', 'tmin', 'nmax', 'tmax', 'nmean', 'tmean', 'nsum', 'tsum']:
                        if 1 <= len(args) and len(args) <= 3:
                            arg_list = [(args[0], 'p')]
                            if len(args) >= 2:
                                arg_list.append((args[1], 'con'))
                            if len(args) == 3:
                                arg_list.append((args[2], 'def'))
                        else:
                            msg = 'Function <' + fx + '> takes 1 property argument, 1 property argument and 1 conditions arguments, or 1 property argument and 1 conditions argument and 1 default value argument.'
                        
                    # check content of arguments:
                    result = '0'
                    a = 0
                    while len(msg) == 0 and a < len(arg_list):
                        arg, arg_type = arg_list[a]
                        if len(arg) == 0:
                            msg = 'Argument ' + str(a+1) + ' of function ' + fx + ' is missing.'
                        else:
                            # k-type arguments must not contain idx, nidx, or any state or property names:
                            if arg_type == 'k':
                                if 'idx' in arg or 'nidx' in arg or any(x in arg for x in info.states_list) or any(x in arg for x in info.props_list):
                                    msg = 'Argument ' + str(a+1) + ' of function <' + fx + '> may not contain state names, property names, or terms \'idx\' and \'nidx\', unless inside another function.'
                            # state arguments must have form 'S' or 'S1|S2|S3...':
                            elif arg_type == 's':
                                states = arg.split('|')
                                if not all(s in info.states_list for s in states):
                                    msg = 'Argument ' + str(a+1) + ' of function <' + fx + '> must have format \'S\' or \'S1|S2|S3...\', where S is a state name.'
                            # property arguments must have form 'P':
                            elif arg_type == 'p':
                                if arg not in info.props_list:
                                    msg = 'Argument ' + str(a+1) + ' of function <' + fx + '> must be a property name.'
                            # property arguments must have form 'def=k', where k meets conditions for k-type arguments: 
                            elif arg_type == 'def':
                                if 'def=' not in arg:
                                    msg = 'Argument ' + str(a+1) + ' of function <' + fx + '> must set a default value for function output using format \'def = k\'.'
                                elif 'idx' in arg[4:] or 'nidx' in arg[4:] or any(x in arg[4:] for x in info.states_list) or any(x in arg[4:] for x in info.props_list):
                                    msg = 'Default value of argument ' + str(a+1) + ' of function ' + fx + ' may not contain state names, property names, or terms \'idx\' and \'nidx\', unless inside another function.'
                            # conditions arguments may contain nidx only if function is n function:
                            elif arg_type == 'con':
                                if 'nidx' in arg and fx not in ['ncount', 'nrand', 'nsamp', 'nmin', 'nmax', 'nmean', 'nsum']:
                                    msg = 'Argument ' + str(a+1) + ' of function <' + fx + '> may not contain \'nidx\' as this term is reserved for n-functions.'

                        a = a + 1

                # substitute result:
                if len(msg) == 0:
                    expr = expr.replace(fx + '(' + orig_arg + ')', result)
                    p = p + 1

        # there is an error if expression contains function name, idx, nidx, or any state or property name:
        if len(msg) == 0:
            fxs = [fx for fx in info.function_names if fx in expr]
            if len(fxs) > 0:
                error = True
                msg = 'Function <' + fxs[0] + '> must be immediately followed by (.'
            elif 'idx' in expr or 'nidx' in expr or any(x in expr for x in info.states_list) or any(x in expr for x in info.props_list):
                error = True
                msg = 'State names, property names, and terms \'idx\' and \'nidx\' must be inside function arguments.'
            
        return msg


    ####### INITIAL STATE FUNCTIONS #######


    # (un)assigns clicked cell to selected initial state:
    def select_cell(self, event):
        # get state:
        state = self.state_select.get()
        if state != 'Select a state':
            # get shape:
            s = int(self.sim_canvas.gettags(self.sim_canvas.find_withtag('current')[0])[0])
            # if shape is in state, remove it:
            if s in info.initial_states[state]:
                info.initial_states[state].remove(s)
                self.sim_canvas.itemconfig(info.shape_IDs[s], fill = info.canvas_col)
                self.grid_info.itemconfig(state, text = str(len(info.initial_states[state])))
                info.remaining_cells = info.remaining_cells + 1
            # else shape not in state:
            else:
                # remove shape from any other initial state:
                for init in info.initial_states:
                    if s in info.initial_states[init]:
                        info.initial_states[init].remove(s)
                        self.grid_info.itemconfig(init, text = str(len(info.initial_states[init])))
                        info.remaining_cells = info.remaining_cells + 1
                # add shape to this state:
                info.initial_states[state].append(s)
                self.sim_canvas.itemconfig(info.shape_IDs[s], fill = info.states[state])
                self.grid_info.itemconfig(state, text = str(len(info.initial_states[state])))
                info.remaining_cells = info.remaining_cells - 1
            # update remaining cells label:
            self.grid_info.itemconfig('_', text = str(info.remaining_cells) + '/' + str(info.num_cells))
            # adjust save_sim_button if necessary:
            if info.remaining_cells == 0:
                self.save_sim_button.config(state = tk.ACTIVE)
            else:
                self.save_sim_button.config(state = tk.DISABLED)  
        else:
            self.note.config(text = 'Select a state from list.')


    # adds all remaining shapes to selected initial state:
    def select_all_cells(self):
        # get state:
        state = self.state_select.get()
        if state != 'Select a state':
            # put remaining shapes into state and change color on sim_canvas:
            for shape in range(0, len(info.shapes_list)):
                if not any(shape in info.initial_states[init] for init in info.initial_states):
                    info.initial_states[state].append(shape)
                    self.sim_canvas.itemconfig(info.shape_IDs[shape], fill = info.states[state])
            # update grid_info:
            self.write_grid_info()
            # reset selection parameters:
            self.reset_initial_states_selection()
        else:
            self.note.config(text = 'Select a state from list.')
            

    # removes shapes in selected initial state from that initial state:
    def select_no_cells(self):
        # get state:
        state = self.state_select.get()
        if state != 'Select a state':
            # turn shapes in state back to canvas_col:
            for shape in info.initial_states[state]:
                self.sim_canvas.itemconfig(info.shape_IDs[shape], fill = info.canvas_col)
            # empty out state:
            info.initial_states[state] = []
            # update grid_info:
            self.write_grid_info()
            # reset selection parameters:
            self.reset_initial_states_selection()
        else:
            self.note.config(text = 'Select a state from list.')


    # adds remaining shapes with full set of neighbors to selected initial state:
    def select_cells_with_all_neighbors(self):
        # get state:
        state = self.state_select.get()
        if state != 'Select a state':
            # find shapes with all neighbors:
            cells_list = []
            num = len(info.neighbors)
            for shape in range(0, len(info.shapes_list)):
                if None not in info.neighbors_list[shape]:
                    cells_list.append(shape)
            # remove cells from other states:
            for init in info.initial_states:
                if init != state:
                    remove_cells = [s for s in cells_list if s in info.initial_states[init]]
                    for s in remove_cells:
                        self.sim_canvas.itemconfig(info.shape_IDs[s], fill = info.canvas_col)
                    info.initial_states[init] = [s for s in info.initial_states[init] if s not in cells_list]
            # add cells to state if not already present:
            col = info.states[state]
            for s in cells_list:
                if s not in info.initial_states[state]:
                    self.sim_canvas.itemconfig(info.shape_IDs[s], fill = col)
                    info.initial_states[state].append(s)
            # update grid_info:
            self.write_grid_info()
            # reset selection parameters:
            self.reset_initial_states_selection()
        else:
            self.note.config(text = 'Select a state from list.')


    # adds remaining shapes without full set of neighbors to selected initial state:
    def select_cells_missing_neighbors(self):
        # get state:
        state = self.state_select.get()
        if state != 'Select a state':
            # find shapes missing neighbors:
            cells_list = []
            num = len(info.neighbors)
            for shape in range(0, len(info.shapes_list)):
                if None in info.neighbors_list[shape]:
                    cells_list.append(shape)
            # remove cells from other states:
            for init in info.initial_states:
                if init != state:
                    remove_cells = [s for s in cells_list if s in info.initial_states[init]]
                    for s in remove_cells:
                        self.sim_canvas.itemconfig(info.shape_IDs[s], fill = info.canvas_col)
                    info.initial_states[init] = [s for s in info.initial_states[init] if s not in cells_list]
            # add cells to state if not already present:
            col = info.states[state]
            for s in cells_list:
                if s not in info.initial_states[state]:
                    self.sim_canvas.itemconfig(info.shape_IDs[s], fill = col)
                    info.initial_states[state].append(s)
            # update grid_info:
            self.write_grid_info()
            # reset selection parameters:
            self.reset_initial_states_selection()
        else:
            self.note.config(text = 'Select a state from list.')


    # adds given number of random shapes (provided number <= remaining shapes) to selected initial state:
    def select_random_cells(self):
        # get state and number of random cells:
        state = self.state_select.get()
        if state != 'Select a state':
            random_cells = self.random_entry.get().strip()
            if len(random_cells) == 0:
                self.note.config(text = 'Enter the number of shapes to randomly choose in the box to the right.')
                self.choice.set(None)
            elif not all(x in ['0', '1', '2', '3', '4', '5', '6', '7', '8', '9'] for x in random_cells):
                self.note.config(text = 'Number of shapes must be a positive integer.')
            else:
                random_cells = int(random_cells)
                rem_cells = [c for c in range(0, len(info.shapes_list)) if not any(c in info.initial_states[init] for init in info.initial_states)]
                if random_cells > info.remaining_cells:
                    self.note.config(text = 'Cannot randomly select more shapes than number of unassigned shapes.')
                else:
                    # choose random cells and add to state:
                    new_cells = sample(rem_cells, random_cells)
                    info.initial_states[state] = info.initial_states[state] + new_cells
                    for shape in new_cells:
                        self.sim_canvas.itemconfig(info.shape_IDs[shape], fill = info.states[state])
                    # update grid_info:
                    self.write_grid_info()
                    # reset selection parameters:
                    self.reset_initial_states_selection()
        else:
            self.note.config(text = 'Select a state from list.')


    # sets state_select and variable choice back to default/null:
    def reset_initial_states_selection(self):
        self.state_select.set('Select a state')
        self.choice.set(None)
        self.random_entry.delete(0, 'end')
        self.note.config(text = '')


    # triggered by clicking button 'Clear initial states':
    def clear_initial(self):
        # deselect choice and clear random_entry:
        self.choice.set(None)
        self.random_entry.delete(0, 'end')
        # clear out initial_states:
        for state in info.states:
            info.initial_states[state] = []
        # turn all shapes back to canvas_col:
        for shape in info.shape_IDs:
            self.sim_canvas.itemconfig(info.shape_IDs[shape], fill = info.canvas_col)
        # update grid_info:
        self.write_grid_info()

    
    # creates save_or_load_popup class instance to save simulatio parameters:
    def save_params(self):
        info.popup_content = ['save', 'params']
        window = save_or_load_popup(self)
        window.grab_set()


    ####### SIMULATION FUNCTIONS #######

    
    # triggered when 'New simulation" button is clicked and resets simulation to time step 0:
    def new_sim(self):
        # show note:
        self.note.config(text = 'Resetting simulation...')
        self.update()
        # reset:
        self.manage_data(['clear sim'])
        # initialize states and properties:
        error = self.initialize_step_0()
        if not error:
            # return canvas cells to initial states:
            for state in info.initial_states:
                col = info.states[state]
                for c in info.initial_states[state]:
                    self.sim_canvas.itemconfig(info.shape_IDs[c], fill = col)
            self.update()
            # set grid_mode to 'sim:
            info.grid_mode = 'sim'
            self.set_grid_mode()


    # changes grid_mode to add_steps:
    def add_steps(self):
        # clear entries: 
        self.compute_steps_entry.delete(0, 'end')
        self.compute_steps_entry.focus_set()
        # set grid_mode to 'add_steps':
        info.grid_mode = 'add_steps'
        self.set_grid_mode()
        # update current timesteps:
        self.num_steps_label.config(text = 'Time steps currently in simulation: ' + str(info.max_timestep))


    # sets grid_mode to view_sim:
    def view_sim(self):
        if info.max_timestep == 0:
            self.note.config(text = 'Compute one or more time steps before viewing simulation.')
        else:
            # set grid_mode to 'view_sim':
            info.grid_mode = 'view_sim'
            self.set_grid_mode()
            self.update()


    # creates save_or_load_popup class instance to save simulation steps:
    def save_steps(self):
        info.popup_content = ['save', 'steps']
        # open window:
        window = save_or_load_popup(self)
        window.grab_set()


    # creates save_or_load_popup class instance to load simulation steps:
    def load_steps(self):
        info.popup_content = ['load', 'steps']
        # open window:
        window = save_or_load_popup(self)
        window.grab_set()


    # creates save_or_load_popup class instance to make spreadsheet:
    def make_spreadsheet(self):
        info.popup_content = ['save', 'spreadsheet']
        # open window:
        window = save_or_load_popup(self)
        window.grab_set()
        

    # gets information listed in 'items' about shapes at time step step:
    def get_step_info(self, step, items):
        step_info = {c : {i : 0 for i in items} for c in info.visible_shapes}
        
        fid = open('STEPS.txt', 'r')    
        fid.seek(info.step_lines[step])
        done = False
        while not done:
            line = fid.readline()
            if 'STEP ' + str(step) + ':' in line:
                while not done:
                    line = fid.readline()
                    item = line[0:line.index(':')]
                    if item in items:
                        vals = line[line.index(':')+2:].split(',')
                        if item == 'states':
                            for c in info.visible_shapes:
                                step_info[c][item] = info.states_list[int(vals[c])]
                        else:
                            for c in info.visible_shapes:
                                step_info[c][item] = float(vals[c])
                        items.remove(item)
                        if len(items) == 0:
                            done = True
        fid.close()

        return step_info


    # adjusts color of shapes on sim_canvas to correspond to timestep step:
    def color_step(self, step):
        # adjust sim_canvas:
        step_info = self.get_step_info(step, [info.view_category])
        if info.view_category == 'states':
            vals = [info.states[step_info[c]['states']] for c in info.visible_shapes]
        else:
            vals = [self.hex_color_code(step_info[c][info.view_category], info.prop_range[0], info.prop_range[1], info.color_scheme) for c in info.visible_shapes]
        for c in range(0, len(info.visible_shapes)):
            self.sim_canvas.itemconfig(info.shape_IDs[info.visible_shapes[c]], fill = vals[c])
        # update:
        self.update()


    ####### COMPUTATION FUNCTIONS #######

    
    # evaluates an arithmetic expression and returns a float (or None if error):
    def PEMDAS(self, expr):
        # check if expr is already a number:
        if self.is_float(expr):
            result = float(expr)
            
        else:
            # replace None with 0:
            expr = expr.replace('None', '0')

            try:
                # evaluate exponents:
                while '^' in expr:
                    match = re.search('(' + info.numex + ')\^(~?)(' + info.numex + ')', expr)
                    if len(match.group()) == 0:
                        result = None
                    else:
                        if match.group(2) == '~':
                            res = float(match.group(1))**(-float(match.group(3)))
                        else:
                            res = float(match.group(1))**float(match.group(3))
                        expr = expr.replace(match.group(), str(res))

                # evaluate multiplication:
                while '*' in expr:
                    match = re.search('(' + info.numex + ')\*(~?)(' + info.numex + ')', expr)
                    if len(match.group()) == 0:
                        result = None
                    else:
                        if match.group(2) == '~':
                            res = float(match.group(1))*(-float(match.group(3)))
                        else:
                            res = float(match.group(1))*float(match.group(3))
                        expr = expr.replace(match.group(), str(res))

                # evaluate division:
                while '/' in expr:
                    match = re.search('(' + info.numex + ')/(~?)(' + info.numex + ')', expr)
                    if len(match.group()) == 0:
                        result = None
                    else:
                        if match.group(2) == '~':
                            res = float(match.group(1))/(-float(match.group(3)))
                        else:
                            res = float(match.group(1))/float(match.group(3))
                        expr = expr.replace(match.group(), str(res))

                # substitute ~ -> -:
                expr = expr.replace('~', '-')

                # substitute -- -> +:
                expr = expr.replace('--', '+')

                # sum numbers:
                expr = re.findall(info.numex, expr)
                if len(expr) == 0:
                    result = None
                else:
                    result = sum([float(k) for k in expr])

            except:
                result = None

        return result


    # evaluates expressions containing comparators and/or logical symbols and returns int 0 or 1 (or None if error):
    def evaluate(self, expr):
        # check if expr is '0' or '1':
        if expr == '1':
            or_result = 1
        elif expr == '0':
            or_result = 0
        else:
            error = False
            done = False
            while not done and not error:
                # find innermost sets of brackets:
                brackets = re.findall('\[([^\[\]]+)\]', expr)
                brackets = list(set(brackets))
                if len(brackets) == 0:
                    brackets = [expr]
                oa = 0
                while not error and not done and oa < len(brackets):                    
                    orig_arg = brackets[oa]
                    # split into 'or' groups:
                    or_groups = orig_arg.split('|')
                    if '1' in or_groups:
                        or_result = '1'
                    else:
                        or_result = '0'
                        o = 0
                        while not error and or_result == '0' and o < len(or_groups):
                            if or_groups[o] == '0':
                                o = o + 1
                            else:
                                # split into 'and' groups:
                                and_groups = or_groups[o].split('&')
                                if '0' in and_groups:
                                    and_result = '0'
                                else:
                                    and_result = '1'
                                    a = 0
                                    while not error and and_result == '1' and a < len(and_groups):
                                        if and_groups[a] == '1':
                                            a = a + 1
                                        else:
                                            # use PEMDAS function if necessary between symbols:
                                            matches = re.findall('(?:[^(?:<=|<|>=|>|!=|=)]+|(?:<=|<|>=|>|!=|=))', and_groups[a])
                                            for m in range(0, len(matches), 2):
                                                res = self.PEMDAS(matches[m])
                                                if res is None:
                                                    error = True
                                                else:
                                                    matches[m] = res

                                            if not error:
                                                # test and_group[a]:
                                                match_result = True
                                                m = 1
                                                while match_result and m < len(matches):
                                                    if (matches[m] == '<=' and matches[m-1] <= matches[m+1] or
                                                        matches[m] == '<' and matches[m-1] < matches[m+1] or
                                                        matches[m] == '>=' and matches[m-1] >= matches[m+1] or
                                                        matches[m] == '>' and matches[m-1] > matches[m+1] or
                                                        matches[m] == '!=' and matches[m-1] != matches[m+1] or
                                                        matches[m] == '=' and matches[m-1] == matches[m+1]):
                                                        m = m + 2
                                                    else:
                                                        match_result = False
                                                
                                                # if True, move to next and_group; else False:
                                                if match_result:
                                                    a = a + 1
                                                else:
                                                    and_result = '0'

                                # if True, or_result is True; else move to next or_group:
                                if and_result == '1':
                                    or_result = '1'
                                else:
                                    o = o + 1

                    # substitute result:
                    if orig_arg == expr:
                        done = True
                    else:
                        expr = expr.replace('[' + orig_arg + ']', or_result)
                        # move to next set of brackets:
                        oa = oa + 1

            # if error, return None:
            if error:
                or_result = None
            # convert string result to int:
            else:
                or_result = int(or_result)

        return or_result
        

    # evaluates an expression and returns a float or Boolean (or None if error):
    def simplify(self, cell, step, expr, prev_states, prev_props):
        expr = expr.replace(' ', '')
        
        # convert 'True' to '1' and 'False' to '0':
        expr = expr.replace('True', '1')
        expr = expr.replace('False', '0')

        # replace variables:
        expr = expr.replace('index', str(cell))
        expr = expr.replace('timestep', str(step))
        expr = expr.replace('numshapes', str(info.num_cells))

        # replace Nn expressions with index of cell:
        neighbor_exprs = list(set(re.findall('N\d+', expr)))
        for n in neighbor_exprs:
            neighbor = int(n[1:]) - 1
            if neighbor < 0 or neighbor >= len(info.neighbors_list[cell]):
                idx = 'None'
            else:
                idx = str(info.neighbors_list[cell][neighbor])
            expr = expr.replace(n, idx)

        # replace - with ~:
        expr = expr.replace('-', '~')

        error = False
        # simplify sets of innermost parentheses and use PEMDAS function until no parentheses remain:
        while not error and '(' in expr:
            # find innermost sets of parentheses and function name if applicable:
            parens = re.findall('([a-z]*)\(([^()]*)\)', expr)
            parens = list(set(parens))
            p = 0
            while not error and p < len(parens):
                # get function name:
                fx = parens[p][0]
                orig_arg = parens[p][1]
                # if there is no function name:
                if len(fx) == 0:
                    # if statement contains idx, nidx, or any state or property names, replace parentheses with brackets:
                    if 'idx' in orig_arg or 'nidx' in orig_arg or any(x in orig_arg for x in info.states_list) or any(x in orig_arg for x in info.props_list):
                        result = '[' + orig_arg + ']'
                    # if statement contains a logical or comparator, use evaluate function:
                    elif any(x in orig_arg for x in ['<', '>', '=', '&', '|']):
                        res = self.evaluate(orig_arg)
                        if res is None:
                            error = True
                        else:
                            result = str(res)
                    # else use PEMDAS function:
                    else:
                        res = self.PEMDAS(orig_arg)
                        if res is None:
                            error = True
                        else:
                            result = str(res)

                # if function takes only one argument:
                elif fx in ['floor', 'ceil', 'abs', 'sin', 'cos', 'ln', 'exp']:
                    args = orig_arg.split(',')
                    args = [self.PEMDAS(arg) for arg in args]
                    if any(k is None for k in args):
                        error = True
                    else:
                        res = self.PEMDAS(args[0])
                        if res is None:
                            error = True
                        elif fx == 'floor':
                            result = str(floor(res))
                        elif fx == 'ceil':
                            result = str(ceil(res))
                        elif fx == 'abs':
                            result = str(abs(res))
                        elif fx == 'sin':
                            result = str(sin(res))
                        elif fx == 'cos':
                            result = str(cos(res))
                        elif fx == 'ln':
                            if res <= 0:
                                error = True
                                expr = expr + ' (ln defined for values >= 0)'
                            else:
                                result = log(res)
                        elif fx == 'exp':
                            result = str(exp(res))
                            
                # if function name takes multiple arguments:
                elif fx in ['min', 'max', 'mean', 'unifrand', 'gaussrand', 'round', 'mod', 'log']:
                    args = orig_arg.split(',')
                    args = [self.PEMDAS(arg) for arg in args]
                    if any(k is None for k in args):
                        error = True

                    elif fx in ['min', 'max', 'mean']:
                        if fx == 'min':
                            result = str(min(args))
                        elif fx == 'max':
                            result = str(max(args))
                        elif fx == 'mean':
                            result = str(sum(args)/len(args))

                    elif fx in ['unifrand', 'gaussrand', 'round', 'mod', 'log']:
                        if fx == 'unifrand':
                            result = str(args[0] + (args[1]-args[0])*random())
                        elif fx == 'gaussrand':
                            result = str(gauss(args[0], args[1]))
                        elif fx == 'round':
                            result = str(round(args[0], int(args[1])))
                        elif fx == 'mod':
                            result = str(args[0]%args[1])
                        elif fx == 'log':
                            if args[0] <= 0:
                                error = True
                                expr = expr + ' (log defined for values >= 0)'
                            else:
                                result = str(log(args[0], args[1]))

                # if function name is 'not':
                elif fx == 'not':
                    args = orig_arg.split(',')
                    num = self.PEMDAS(args[0])
                    if num is None:
                        error = True
                    elif num == 1:
                        result = '0'
                    elif num == 0:
                        result = '1'
                    else:
                        if len(args) == 2:
                            res = args[1].replace('def=', '')
                            res = self.PEMDAS(res)
                            if res is None:
                                error = True
                            else:
                                result = str(res)
                        else:
                            result = '0'

                # if function name is 'prob':
                elif fx == 'prob':
                    args = orig_arg.split(',')
                    res = self.PEMDAS(args[0])
                    if res is None:
                        error = True
                    elif res <= 0:
                        result = '0'
                    elif res >= 1:
                        result = '1'
                    elif random() <= res:
                        result = '1'
                    else:
                        result = '0'

                # if function name is 'xpos' or 'ypos':
                elif fx in ['xpos', 'ypos']:
                    args = orig_arg.split(',')
                    c = args[0]
                    if c == 'self':
                        idx = cell
                    elif c == 'None':
                        idx = None
                    else:
                        res = self.PEMDAS(c)
                        if res is None:
                            error = True
                        else:
                            idx = int(res)
                            if idx < 0 or idx >= info.num_cells:
                                idx = None
                    if not error:
                        if idx is None:
                            if len(args) == 2:
                                res = args[1].replace('def=', '')
                                res = self.PEMDAS(res)
                                if res is None:
                                    error = True
                                else:
                                    result = str(res)
                            else:
                                result = '0'
                        else:
                            if fx == 'xpos':
                                result = str(info.shapes_list[idx][0])
                            else:
                                result = str(info.shapes_list[idx][1])

                # if function name is 'exists':
                elif fx == 'exists':
                    args = orig_arg.split(',')
                    arg = args[0]
                    if arg == 'self':
                        result = '1'
                    elif arg == 'None':
                        result = '0'
                    else:
                        res = self.PEMDAS(arg)
                        if res is None:
                            error = True
                        else:
                            idx = int(res)
                            if 0 <= idx and idx <= info.num_cells:
                                result = '1'
                            else:
                                result = '0'

                # if function name is 'instate':
                elif fx == 'instate':
                    args = orig_arg.split(',')
                    c = args[0]
                    if c == 'self':
                        idx = cell
                    elif c == 'None':
                        idx = None
                    else:
                        res = self.PEMDAS(c)
                        if res is None:
                            error = True
                        else:
                            idx = int(res)
                            if idx < 0 or idx >= info.num_cells:
                                idx = None
                    if not error:
                        if idx is None:
                            if len(args) == 3:
                                res = args[2].replace('def=', '')
                                res = self.PEMDAS(res)
                                if res is None:
                                    error = True
                                else:
                                    result = str(res)
                            else:
                                result = '0'
                        else:
                            states = args[1].split('|')
                            if prev_states[idx] in states:
                                result = '1'
                            else:
                                result = '0'

                # if function name is 'val':
                elif fx == 'val':
                    args = orig_arg.split(',')
                    c = args[0]
                    prop = args[1]
                    if c == 'self':
                        idx = cell
                    elif c == 'None':
                        idx = None
                    else:
                        res = self.PEMDAS(c)
                        if res is None:
                            error = True
                        elif res%1 != 0:
                            idx = None
                        else:
                            idx = int(res)
                            if idx < 0 or idx >= info.num_cells:
                                idx = None
                    if not error:
                        if idx is None:
                            if len(args) == 3:
                                res = args[2].replace('def=', '')
                                res = self.PEMDAS(res)
                                if res is None:
                                    error = True
                                else:
                                    result = str(res)
                            else:
                                result = '0'
                        else:
                            result = str(prev_props[idx][prop])
            
                # if function name is 'nsum', 'nmin', 'nmax', 'nmean':
                elif fx in ['nsum', 'nmin', 'nmax', 'nmean']:
                    args = orig_arg.split(',')
                    prop = args[0]
                    if len(args) == 1:
                        cells_list = [x for x in info.neighbors_list[cell] if x is not None]
                    else:
                        cells_list = self.get_cells('neighbors', cell, args[1], prev_states, prev_props)
                    if cells_list is None:
                        error = True
                    else:
                        vals = [prev_props[x][prop] for x in cells_list]
                        if len(vals) == 0:
                            if len(args) == 3:
                                res = args[2].replace('def=', '')
                                res = self.PEMDAS(res)
                                if res is None:
                                    error = True
                                else:
                                    result = str(res)
                            else:
                                result = '0'
                        else:
                            if fx == 'nsum':
                                result = str(sum(vals))
                            elif fx == 'nmin':
                                result = str(min(vals))
                            elif fx == 'nmax':
                                result = str(max(vals))
                            elif fx == 'nmean':
                                result = str(sum(vals)/len(vals))
     
                # if function name is 'tsum', 'tmin', 'tmax', 'tmean':
                elif fx in ['tsum', 'tmin', 'tmax', 'tmean']:
                    # check if this has already been computed:
                    if (fx, orig_arg) in info.fixed_step_vals:
                        result = info.fixed_step_vals[(fx, orig_arg)]
                    # else compute and add:
                    else:
                        args = orig_arg.split(',')
                        prop = args[0]
                        if len(args) == 1:
                            cells_list = [x for x in range(0, info.num_cells)]
                        else:
                            cells_list = self.get_cells('total', None, args[1], prev_states, prev_props)
                        if cells_list is None:
                            error = True
                        else:
                            vals = [prev_props[x][prop] for x in cells_list]
                            if len(vals) == 0:
                                if len(args) == 3:
                                    res = args[2].replace('def=', '')
                                    res = self.PEMDAS(res)
                                    if res is None:
                                        error = True
                                    else:
                                        result = str(res)
                                else:
                                    result = '0'
                            else:
                                if fx == 'tsum':
                                    result = str(sum(vals))
                                elif fx == 'tmin':
                                    result = str(min(vals))
                                elif fx == 'tmax':
                                    result = str(max(vals))
                                elif fx == 'tmean':
                                    result = str(sum(vals)/len(vals))
                            info.fixed_step_vals[(fx, orig_arg)] = result

                # if function name is 'ncount':
                elif fx == 'ncount':
                    if len(orig_arg) == 0:
                        result = str(len([x for x in info.neighbors_list[cell] if x is not None]))
                    else:
                        cells_list = self.get_cells('neighbors', cell, orig_arg, prev_states, prev_props)
                        if cells_list is None:
                            error = True
                        else:
                            result = str(len(cells_list))

                # if function name is 'tcount':
                elif fx == 'tcount':
                    # check if this has already been computed:
                    if (fx, orig_arg) in info.fixed_step_vals:
                        result = info.fixed_step_vals[(fx, orig_arg)]
                    # else compute and add:
                    else:
                        if len(orig_arg) == 0:
                            result = str(info.num_cells)
                        else:
                            cells_list = self.get_cells('total', cell, orig_arg, prev_states, prev_props)
                            if cells_list is None:
                                error = True
                            else:
                                result = str(len(cells_list))
                        if not error:
                            info.fixed_step_vals[(fx, orig_arg)] = result

                # if function name is 'nrand':
                elif fx == 'nrand':
                    args = orig_arg.split(',')
                    conditions = args[0]
                    if len(conditions) == 0:
                        cells_list = [x for x in info.neighbors_list[cell] if x is not None]
                    else:
                        cells_list = self.get_cells('neighbors', cell, conditions, prev_states, prev_props)
                    if cells_list is None:
                        error = True
                    elif len(cells_list) == 0:
                        if len(args) == 2:
                            res = args[1].replace('def=', '')
                            res = self.PEMDAS(res)
                            if res is None:
                                error = True
                            else:
                                result = str(res)
                        else:
                            result = '0'
                    elif len(cells_list) == 1:
                        result = str(cells_list[0])
                    else:
                        result = str(cells_list[floor(len(cells_list)*random())])

                # if function name is 'trand':
                elif fx == 'trand':
                    args = orig_arg.split(',')
                    conditions = args[0]
                    if len(conditions) == 0:
                        cells_list = [x for x in range(0, info.num_cells)]
                    # check if cells_list has already been computed from conditions:
                    elif (fx, conditions) in info.fixed_step_vals:
                        cells_list = info.fixed_step_vals[(fx, conditions)]
                    # else compute and add:
                    else:
                        cells_list = self.get_cells('total', None, conditions, prev_states, prev_props)
                        if cells_list is None:
                            error = True
                        else:
                            info.fixed_step_vals[(fx, conditions)] = cells_list
                    if not error:
                        if len(cells_list) == 0:
                            if len(args) == 2:
                                res = args[1].replace('def=', '')
                                res = self.PEMDAS(res)
                                if res is None:
                                    error = True
                                else:
                                    result = str(res)
                            else:
                                result = '0'
                        elif len(cells_list) == 1:
                            result = str(cells_list[0])
                        else:
                            result = str(cells_list[floor(len(cells_list)*random())])

                # if function name is 'nsamp':
                elif fx == 'nsamp':
                    args = orig_arg.split(',')
                    prop = args[0]
                    if len(args) >= 2:
                        conditions = args[1]
                        cells_list = self.get_cells('neighbors', cell, conditions, prev_states, prev_props)
                    else:
                        cells_list = [x for x in info.neighbors_list[cell] if x is not None]

                    if cells_list is None:
                        error = True
                    else:
                        cells_list = [idx for idx in cells_list if prev_props[idx][prop] >= 0]
                        vals = [prev_props[idx][prop] for idx in cells_list]
                        if len(cells_list) == 0:
                            if len(args) == 3:
                                res = args[2].replace('def=', '')
                                res = self.PEMDAS(res)
                                if res is None:
                                    error = True
                                else:
                                    result = str(res)
                            else:
                                result = '0'
                        elif len(cells_list) == 1:
                            result = str(cells_list[0])
                        elif sum(vals) == 0:
                            result = str(cells_list[floor(len(cells_list)*random())])
                        else:
                            vals = [val/sum(vals) for val in vals]
                            num = random()
                            c = 0
                            while num > vals[c] and c < len(cells_list):
                                num = num - vals[c]
                                c = c + 1
                            result = str(cells_list[c])

                # if function name is 'tsamp':
                elif fx == 'tsamp':
                    args = orig_arg.split(',')
                    prop = args[0]
                    if len(args) >= 2:
                        conditions = args[1]
                    else:
                        conditions = ''
                        
                    if (fx, conditions) in info.fixed_step_vals:
                        cells_list = info.fixed_step_vals[(fx, conditions)][0]
                        vals = info.fixed_step_vals[(fx, conditions)][1]
                    else:
                        if len(args) >= 2:
                            cells_list = self.get_cells('total', None, conditions, prev_states, prev_props)
                        else:
                            cells_list = [x for x in range(0, info.num_cells)]
                            
                        if cells_list is None:
                            error = True
                        else:
                            cells_list = [idx for idx in cells_list if prev_props[idx][prop] >= 0]
                            vals = [prev_props[idx][prop] for idx in cells_list]
                            info.fixed_step_vals[(fx, conditions)] = [cells_list, vals]

                    if not error:
                        if len(cells_list) == 0:
                            if len(args) == 3:
                                res = args[2].replace('def=', '')
                                if self.is_float(res):
                                    result = res
                                else:
                                    error = True
                            else:
                                result = '0'
                        elif len(cells_list) == 1:
                            result = str(cells_list[0])
                        else:
                            if sum(vals) == 0:
                                result = str(cells_list[floor(len(cells_list)*random())])
                            else:
                                vals = [val/sum(vals) for val in vals]
                                num = random()
                                c = 0
                                while num > vals[c] and c < len(cells_list):
                                    num = num - vals[c]
                                    c = c + 1
                                result = str(cells_list[c])
                                
                # OTHER FUNCTIONS HERE

                else:
                    error = True
                    
                # substitute result:
                if not error:
                    if fx in info.noise_function_names:
                        idx = expr.find(fx + '(' + orig_arg + ')')
                        expr = expr[0:idx] + result + expr[idx+len(fx)+len(orig_arg)+2:]
                    else:
                        expr = expr.replace(fx + '(' + orig_arg + ')', result)
                    p = p + 1


        if error:
            result = expr
        else:
            # if statement is a logical, use evaluate function:
            while not error and any(x in expr for x in ['<', '>', '=', '&', '|']):
                brackets = re.findall('\[([^\[\]]+)\]', expr)
                if len(brackets) == 0:
                    res = self.evaluate(expr)
                    if res is None:
                        error = True
                    else:
                        expr = str(res)
                else:
                    brackets = list(set(brackets))
                    while not error and b < len(brackets):
                        bracket = brackets[b]
                        res = self.evaluate(bracket)
                        if res is None:
                            error = True
                        else:
                            expr = expr.replace('[' + bracket + ']', str(res))
                            b = b + 1
                        
            # use PEMDAS function:
            if not error:
                res = self.PEMDAS(expr)
                if res is None:
                    error = True
                    result = expr
                else:
                    result = round(res, 10)
            
        return result


    # returns a list of cells in category that fit conditions (or None if error):
    def get_cells(self, category, cell, conditions, prev_states, prev_props):
        # make list of cells to check:
        if category == 'neighbors':
            check_list = [x for x in info.neighbors_list[cell] if x is not None]
        elif category == 'total':
            check_list = [x for x in range(0, info.num_cells)]

        # make list of 'idx', 'nidx', and state/prop names in conditions:
        matches = re.findall('([a-zA-Z]+[0-9a-zA-Z_]*)', conditions)
        matches = sorted(list(set(matches)), key = lambda k : len(k), reverse = True)
        
        # make list of cells from check_list that fit conditions using function evaluate:
        cells_list = []
        error = False
        k = 0
        while not error and k < len(check_list):
            c = check_list[k]
            arg = conditions
            for m in matches:
                if m == 'idx':
                    val = str(c)
                elif m == 'nidx':
                    if category == 'neighbors':
                        val = str(info.neighbors_list[cell].index(c)+1)   
                elif m in info.states:
                    if m == prev_states[c]:
                        val = '1'
                    else:
                        val = '0'
                elif m in info.props_list:
                    val = str(prev_props[c][m])  
                arg = arg.replace(m, val)
            res = self.evaluate(arg)
            if res is None:
                error = True
            elif res == 1:
                cells_list.append(c)
            k = k + 1

        if error:
            cells_list = None
        
        return cells_list


    # populates simulation variables for simulation at time step 0 or returns string error message if an expression cannot be simplified:
    def initialize_step_0(self):
        error = False
        
        # initialize states and properties:
        info.step_states = {}
        info.prev_states = {}
        info.step_props = {}
        info.prev_props = {}
        
        # assign None to all shapes in step_states:
        info.step_states = {s : None for s in range(0, info.num_cells)}
        
        # assign initial states to prev_states:
        for state in info.initial_states:
            for s in info.initial_states[state]:
                info.prev_states[s] = state
                
        # assign initial_states to state_counts:
        for state in info.states:
            info.state_counts[state] = [len(info.initial_states[state])]

        # assign 0 as value of each property in step_props:
        info.step_props = {s : {prop : 0 for prop in info.props_list} for s in range(0, info.num_cells)}

        # assign initial property values to prev_props:
        info.prev_props = {s : {prop : 0 for prop in info.props_list} for s in range(0, info.num_cells)}
        p = 0
        while not error and p < len(info.props_list):
            prop = info.props_list[p]
            s = 0
            while not error and s < info.num_cells:
                result = self.simplify(s, 0, info.init_props[info.prev_states[s]][prop], info.prev_states, None)
                if type(result) == str:
                    error = True
                    self.note.config(text = 'Cannot calculate initial value of <' + prop + '> for shape ' + str(s) + '; cannot parse: ' + result.replace('~', '-'))
                else:
                    info.prev_props[s][prop] = result
                s = s + 1
            p = p + 1

        # assign initial property means to prop_means:
        if not error:
            info.prop_means = {}
            for state in info.states:
                info.prop_means[state] = {}
                for prop in info.props_list:
                    vals = [info.prev_props[s][prop] for s in range(0, info.num_cells) if info.prev_states[s] == state]
                    if len(vals) == 0:
                        info.prop_means[state][prop] = [None]
                    else:
                        info.prop_means[state][prop] = [sum(vals)/len(vals)]

        return error


    # takes and checks number of steps to be added, computes steps (if possible), and changes grid_mode to view_sim:
    def compute_steps(self):
        # check that a whole number was entered in add_steps_entry:
        add_steps = self.compute_steps_entry.get().strip()
        if len(add_steps) == 0:
            info.grid_mode = 'sim'
            self.set_grid_mode()
        elif not all(x in ['0', '1', '2', '3', '4', '5', '6', '7', '8', '9'] for x in add_steps):
            self.note.config(text = 'Enter a whole number of additional steps to compute.')
        else:
            # disable back and compute buttons while computing:
            self.back_button.config(state = tk.DISABLED)
            self.compute_button.config(state = tk.DISABLED)
            
            add_steps = int(add_steps)

            # make dictionary of transitions for each state:
            trans_list = {state_init : [state_final for state_final in info.trans[state_init]] for state_init in info.trans}
        
            # open file 'STEPS.txt':
            steps_fid = open('STEPS.txt', 'a')

            # write states_list and values at timestep 0 into file if necessary:
            if info.max_timestep == 0:
                steps_fid.write('LIST OF STATES: ' + ', '.join(info.states_list) + '\n\n')
                info.step_lines[0] = steps_fid.tell()
                steps_fid.write('STEP 0:\n')
                steps_fid.write('states: ' + ', '.join([str(info.states_list.index(info.prev_states[s])) for s in range(0, info.num_cells)]) + '\n')
                for prop in info.props_list:
                    steps_fid.write(prop + ': ' + ', '.join([str(info.prev_props[s][prop]) for s in range(0, info.num_cells)]) + '\n')
                
            # calculate new steps and add to end of file:
            error = False
            msg = ''
            k = 0
            while not error and k < add_steps:
                step = info.max_timestep + k + 1
                
                # update note:
                self.note.config(text = 'Computing step ' + str(step) + '/' + str(info.max_timestep + add_steps))
                self.update()

                # for each shape, calculate prev_prop + delta based on data from previous step:
                delta_props = {s : {p : None for p in info.props_list} for s in range(0, info.num_cells)}
                s = 0
                while not error and s < info.num_cells:
                    state = info.prev_states[s]
                    p = 0
                    while not error and p < len(info.props_list):
                        prop = info.props_list[p]
                        diff = self.simplify(s, step, info.delta_props[state][prop], info.prev_states, info.prev_props)
                        if type(diff) == str:
                            error = True
                            msg = 'Cannot calculate delta of <' + prop + '> for shape ' + str(s) + ' at time step ' + str(k) + '; cannot parse: ' + diff
                        else:
                            delta_props[s][prop] = info.prev_props[s][prop] + diff
                        p = p + 1
                    s = s + 1

                # for each shape, calculate transition based on previous states and delta values calculated above:
                new_states = []
                s = 0
                while not error and s < info.num_cells:
                    transition = False
                    state = info.prev_states[s]
                    if state in trans_list:
                        t = 0
                        while not error and not transition and t < len(trans_list[state]):
                            result = self.simplify(s, step, info.trans[state][trans_list[state][t]], info.prev_states, delta_props)
                            if type(result) == str:
                                error = True
                                msg = 'Cannot evaluate transition expression ' + state + ' -> ' + trans_list[state][t] + '; cannot parse: ' + result
                            elif result == 1:
                                transition = True
                                new_state = trans_list[state][t]
                                info.step_states[s] = new_state
                                new_states.append(s)
                            else:
                                t = t + 1
                    if not transition:
                        info.step_states[s] = state
                    s = s + 1

                # for each shape that transitioned states, calculate new property values based on current states and delta values calculated above:
                s = 0
                while not error and s < info.num_cells:
                    if s in new_states:
                        prev_state = info.prev_states[s]
                        state = info.step_states[s]
                        p = 0
                        while not error and p < len(info.props_list):
                            prop = info.props_list[p]
                            result = self.simplify(s, step, info.trans_props[(prev_state, state)][prop], info.step_states, delta_props)
                            if type(result) == str:
                                error = True
                                msg = 'Cannot calculate value of <' + prop + '> for shape ' + str(s) + ' at time step ' + str(k) + ' after transition ' + state + ' -> ' + trans_list[state][t] + '; cannot parse: ' + result
                            else:
                                info.step_props[s][prop] = result
                            p = p + 1
                    else:
                        info.step_props[s] = {prop : delta_props[s][prop] for prop in info.props_list}
                    s = s + 1
                        

                if error:
                    self.note.config(text = msg)
                    self.update()
                else:
                    # write values at step:
                    info.step_lines[step] = steps_fid.tell()
                    steps_fid.write('STEP ' + str(step) + ':\n')
                    steps_fid.write('states: ' + ', '.join(str(info.states_list.index(info.step_states[s])) for s in range(0, info.num_cells)) + '\n')
                    for prop in info.props_list:
                        steps_fid.write(prop + ': ' + ', '.join([str(info.step_props[s][prop]) for s in range(0, info.num_cells)]) + '\n')

                    # update state_counts:
                    states_list = [info.step_states[s] for s in info.step_states]
                    for state in info.states:
                        info.state_counts[state].append(states_list.count(state))

                    # update prop_means:
                    for state in info.states:
                        for prop in info.props_list:
                            vals = [info.step_props[s][prop] for s in range(0, info.num_cells) if info.step_states[s] == state]
                            if len(vals) == 0:
                                info.prop_means[state][prop].append(None)
                            else:
                                info.prop_means[state][prop].append(sum(vals)/len(vals))

                    # assign step_states and step_props as prev_states and prev_props:
                    info.prev_states = info.step_states.copy()
                    for s in range(0, len(info.shapes_list)):
                        info.prev_props[s] = {}
                        for prop in info.props_list:
                            info.prev_props[s][prop] = info.step_props[s][prop]

                    # reset fixed_step_vals:
                    info.fixed_step_vals = {}

                    # increment step counter:
                    k = k + 1

            # close file:
            steps_fid.close()

            # adjust steps_cleared:
            info.sim_cleared = False

            # enable back and compute buttons when finished computing:
            self.back_button.config(state = tk.NORMAL)
            self.compute_button.config(state = tk.NORMAL)

            if not error:
                # update max_timestep:
                info.max_timestep = info.max_timestep + add_steps
            
                # set grid_mode to 'view_sim':
                info.grid_mode = 'view_sim'
                self.set_grid_mode()


    ####### VISUALIZATION FUNCTIONS #######

    
    # adds sim_prop_frame to display if a property is chosen to be viewed, otherwise removes sim_prop_frame:
    def choose_color_scheme(self, *args):
        if self.view_category.get() == 'states':
            self.sim_prop_frame.grid_remove()
        else:
            self.sim_prop_frame.grid()


    # collections and checks visualization parameters, then populates sim_data and other view_sim variables with data from 'STEPS.txt' for viewing:
    def compile_sim(self):
        problem = False
        # check that view_category has been selected:
        view_category = self.view_category.get()
        if view_category == 'Select view':
            problem = True
            self.note.config(text = 'Select what to view, either states or property values.')
        elif view_category != info.view_category:
            self.manage_data(['clear sim_data'])

        # check that a valid color scheme has been chosen and valid min_prop and max_prop have been entered if view_category is a property:
        if not problem:
            if view_category == 'states':
                color_scheme = None
                min_prop = None
                max_prop = None
            else:
                # check that a color scheme has been chosen:
                color_scheme = self.color_scheme.get()
                if color_scheme == 'Select color scheme':
                    problem = True
                    self.note.config(text = 'Select a color scheme for values of <' + view_category + '>.')
                elif color_scheme != info.color_scheme:
                    self.manage_data(['clear sim_colors'])
                # check that a valid min_prop has been entered:
                if not problem:
                    min_prop = self.min_prop_entry.get().strip()
                    if len(min_prop) == 0:
                        min_prop = None
                    elif not self.is_float(min_prop):
                        problem = True
                        self.note.config(text = 'Enter a valid number as the minimum value for <' + view_category + '>.')
                    else:
                        min_prop = float(min_prop)
                    if len(info.sim_colors) > 0 and info.max_timestep > list(info.sim_colors.keys())[-1] and min_prop is None or min_prop != info.min_prop:
                        self.manage_data(['clear sim_colors'])
                # check that a valid max_prop has been entered:
                if not problem:
                    max_prop = self.max_prop_entry.get().strip()
                    if len(max_prop) == 0:
                        max_prop = None
                    elif not self.is_float(max_prop):
                        problem = True
                        self.note.config(text = 'Enter a valid number as the maximum value for <' + view_category + '>.')
                    else:
                        max_prop = float(max_prop)
                    if len(info.sim_colors) > 0 and info.max_timestep > list(info.sim_colors.keys())[-1] and max_prop is None or max_prop != info.max_prop:
                        self.manage_data(['clear sim_colors'])

        # check that a valid time increment has been entered:
        if not problem:
            time_incr = self.incr_entry.get().strip()
            if not self.is_float(time_incr) or '-' in time_incr:
                problem = True
                self.note.config(text = 'Enter a positive number as the number of seconds per time step.')
            else:
                time_incr = round(float(time_incr), 2)
                self.incr_entry.delete(0, 'end')
                self.incr_entry.insert(0, str(time_incr))
                if info.time_incr is None or time_incr < info.time_incr:
                    self.manage_data(['recompute step time'])

        if not problem:
            # disable view_sim_frame inputs:
            self.compile_sim_button.config(state = tk.DISABLED)

            # update note:
            self.note.config(text = 'Compiling simulation data...')

            # get list of visible shapes:
            canvas_coords = [self.sim_canvas.canvasx(0), self.sim_canvas.canvasy(0), self.sim_canvas.canvasx(info.canvas_dim), self.sim_canvas.canvasy(info.canvas_dim)]
            visible_IDs = self.sim_canvas.find_overlapping(*canvas_coords)
            visible_shapes = []
            for s in visible_IDs:
                tags = self.sim_canvas.gettags(s)
                if len(tags) > 0:
                    shape = int(tags[0])
                    visible_shapes.append(shape)
            if visible_shapes != info.visible_shapes:
                self.manage_data(['clear sim_data'])

            # assign parameters:
            info.view_category = view_category
            info.color_scheme = color_scheme
            info.min_prop = min_prop
            info.max_prop = max_prop
            info.visible_shapes = visible_shapes

            # color cells black:
            for c in visible_shapes:
                self.sim_canvas.itemconfig(info.shape_IDs[c], fill = 'black')
            self.update()
            
            # set grid_mode to 'play_sim':
            info.grid_mode = 'play_sim'
            self.set_grid_mode()


            # if max_timestep is greater than largest step in sim_data, recompile sim_data:
            if len(info.sim_data) == 0 or info.max_timestep > list(info.sim_data.keys())[-1]:
                # find first step missing from sim_data and last_vals:
                if len(info.sim_data) == 0:
                    first_step = 0
                    last_vals = {c : None for c in visible_shapes}
                else:
                    first_step = list(info.sim_data.keys())[-1] + 1
                    last_step_info = self.get_step_info(first_step-1, [view_category])
                    last_vals = {c : last_step_info[c][view_category] for c in visible_shapes}
                
                # complete sim_data using file 'STEPS.txt':
                fid = open('STEPS.txt', 'r')
                num_lines = sum(1 for line in fid)
                fid.seek(0, 0)
                found_first_step = False
                for s in range(0, num_lines):
                    line = fid.readline()
                    if len(line) > 0 and line[0] != '#':
                        # get step:
                        if 'STEP' in line:
                            step = int(line[5:line.index(':')])
                            if step == first_step:
                                found_first_step = True
                            if step >= first_step:
                                info.sim_data[step] = {}
                        # get values:
                        elif found_first_step and line[0:len(view_category)+1] == view_category + ':':
                            vals = line[line.index(':')+2:].split(',')
                            if view_category == 'states':
                                for c in visible_shapes:
                                    vals[c] = int(vals[c])
                            else:
                                for c in visible_shapes:
                                    vals[c] = float(vals[c])
                            # add to sim_data and last_vals:
                            for c in visible_shapes:
                                if vals[c] != last_vals[c]:
                                    info.sim_data[step][c] = vals[c]
                                    last_vals[c] = vals[c]
                fid.close()

                
            # if max_timestep is greater than largest step in sim_colors, recompile sim_colors:
            if len(info.sim_colors) == 0 or info.max_timestep > list(info.sim_colors.keys())[-1]:
                if view_category != 'states':
                    # determine min_prop if necessary:
                    if min_prop is None:
                        min_prop = float('Inf')
                        for s in info.sim_data:
                            for c in info.sim_data[s]:
                                min_prop = min(min_prop, info.sim_data[s][c])
                    # determine max_prop if necessary:
                    if max_prop is None:
                        max_prop = float('-Inf')
                        for s in info.sim_data:
                            for c in info.sim_data[s]:
                                max_prop = max(max_prop, info.sim_data[s][c])
                    # assign both to prop_range:
                    info.prop_range = [min_prop, max_prop]

                # find first step missing from sim_colors:
                if len(info.sim_colors) == 0:
                    first_step = 0
                else:
                    first_step = list(info.sim_colors.keys())[-1] + 1
                
                # complete sim_colors:
                if view_category == 'states':
                    for step in range(first_step, info.max_timestep+1):
                        info.sim_colors[step] = {}
                        for c in info.sim_data[step]:
                            info.sim_colors[step][c] = info.states[info.states_list[info.sim_data[step][c]]]
                else:    
                    for step in range(first_step, info.max_timestep+1):
                        info.sim_colors[step] = {}
                        for c in info.sim_data[step]:
                            info.sim_colors[step][c] = self.hex_color_code(info.sim_data[step][c], min_prop, max_prop, color_scheme)
                            
                # manage data:
                self.manage_data(['recompute step time'])


            # if time_incr needs to be recomputed:
            if info.time_incr is None and len(info.sim_data) >= 2:
                # find time step with most changes:
                max_step = 1
                max_changes = 0
                for step in range(1, info.max_timestep+1):
                    if len(info.sim_data[step]) > max_changes:
                        max_step = step
                        max_changes = len(info.sim_data[step])
                # find length of time to change max_step:
                start = time()
                for c in info.sim_data[max_step]:
                    self.sim_canvas.itemconfig(info.shape_IDs[c], fill = info.sim_colors[max_step][c])
                self.update()
                # reset time_incr if needed (add 0.05 s buffer):
                max_time = time()-start + 0.05
                if max_time > time_incr:
                    time_incr = round(max_time, 2)
                    self.incr_entry.config(state = tk.NORMAL)
                    self.incr_entry.delete(0, 'end')
                    self.incr_entry.insert(0, str(time_incr))
                    self.incr_entry.config(state = tk.DISABLED)
                info.time_incr = time_incr


            # change back to current timestep:
            self.color_step(info.timestep)

            # pause sim to get step_info and enable cell_info function:
            self.pause_sim()


    ####### PLAY SIMULATION FUNCTIONS #######


    # opens a summary class instance and populates graph_menu dropdown with 'states' and property names:
    def view_summary(self):
        # open summary page window:
        window = summary_page(self)
        window.grab_set()
        # populate graph_menu in summary_page:
        window.graph_menu['menu'].delete(0, 'end')
        window.graph_menu['menu'].add_command(label = 'states', command = tk._setit(window.graph, 'states'))
        for prop in info.props_list:
            window.graph_menu['menu'].add_command(label = prop, command = tk._setit(window.graph, prop))


    # triggered when 'Play' button is clicked; plays simulation:
    def play_sim(self):
        # disable play button and enable pause button:
        self.play_sim_button.config(state = tk.DISABLED)
        self.pause_sim_button.config(state = tk.NORMAL)

        # remove cell_frame:
        self.cell_frame.grid_remove()

        # clear step_info:
        info.step_info = {}

        # remove binding from cells on sim_canvas to show current state or value of property when mouse hovers:
        for c in info.visible_shapes:
            self.sim_canvas.tag_unbind(info.shape_IDs[c], '<Button-1>')
        
        # reset simulation to step 0 if already at max_timestep:
        if info.timestep == info.max_timestep:
            info.timestep = 0
        # pause for a second: 
        sleep(1)
        # play sim:
        info.sim_status = 'playing'
        while info.sim_status == 'playing' and info.timestep <= info.max_timestep:
            start = time()
            # make step:
            self.step_entry.delete(0, 'end')
            self.step_entry.insert(0, str(info.timestep))
            if info.timestep%20 == 0:
                self.set_indicator_position(info.timestep)
            else:
                self.sim_status_canvas.move(self.step_indicator, info.step_move, 0)
            for c in info.sim_data[info.timestep]:
                self.sim_canvas.itemconfig(info.shape_IDs[c], fill = info.sim_colors[info.timestep][c])
            self.update()
            # sleep for remaining time_incr:
            rem_time = info.time_incr - time() + start
            sleep(max(0, rem_time))
            # increment timestep:
            info.timestep = info.timestep + 1
        # move back one step:
        info.timestep = info.timestep - 1
        # pause sim at end:
        self.pause_sim()


    # triggered when Pause button is clicked or timestep indicator is being adjusted; pauses simulation playing:
    def pause_sim(self):
        # pause:
        info.sim_status = 'paused'
        self.play_sim_button.config(state = tk.NORMAL)
        self.pause_sim_button.config(state = tk.DISABLED)
        self.update()
        # add binding to cells on sim_canvas to show current state or value of property when mouse hovers:
        for c in info.visible_shapes:
            self.sim_canvas.tag_bind(info.shape_IDs[c], '<Button-1>', self.show_val)
        # get all values for this step:
        info.step_info = self.get_step_info(info.timestep, ['states'] + info.props_list)
        # add cell_frame:
        self.cell_frame.grid()
        if info.view_cell is None:
            self.cell_info.delete('all')
            self.cell_info.create_text(5, 5, text = 'Click on a shape for information', font = ('Helvetica 10 italic'), anchor = 'nw')
        else:
            self.write_cell_info()


    # triggered when 'Cancel' button is clicked on change_param_frame; sets grid_mode to view_sim so that parameters may be adjusted:
    def must_recompile(self):
        # pause:
        info.sim_status = 'paused'
        # remove binding from cells on sim_canvas:
        for c in info.visible_shapes:
            self.sim_canvas.tag_unbind(info.shape_IDs[c], '<Button-1>')
        # set grid_mode to 'view_sim':
        info.grid_mode = 'view_sim'
        self.set_grid_mode()


    # adjusts timestep indicator to step given as input:
    def set_indicator_position(self, step):
        pos = self.sim_status_canvas.coords(self.step_indicator)[0]
        new_pos = (step/info.max_timestep)*(info.indicator_dims[1]-info.indicator_dims[0])+info.indicator_dims[0]
        self.sim_status_canvas.move(self.step_indicator, new_pos-pos, 0)


    # triggers when the position of the timestep indicator is being adjusted on sim_status_canvas (when position is initially clicked):
    def click_adjust_timestep(self, event):
        # pause the simulation:
        self.pause_sim()
        # record current x:
        info.ind_x = event.x
        # add binding to sim_status_canvas:
        self.sim_status_canvas.bind('<Motion>', self.adjust_timestep)
        self.sim_status_canvas.bind('<ButtonRelease-1>', self.unclick_adjust_timestep)
        self.sim_status_canvas.bind('<Leave>', self.unclick_adjust_timestep)


    # triggers when the position of the timestep indicator is being adjusted on sim_status_canvas (when position is being moved):
    def adjust_timestep(self, event):
        # move indicator:
        x = min(info.indicator_dims[1], max(info.indicator_dims[0], event.x))
        if x != info.ind_x:
            self.sim_status_canvas.move(self.step_indicator, x-info.ind_x, 0)
            # update current x:
            info.ind_x = x
            # adjust step_entry:
            step = round(info.max_timestep*(x-info.indicator_dims[0])/(info.indicator_dims[1]-info.indicator_dims[0]))
            self.step_entry.delete(0, 'end')
            self.step_entry.insert(0, str(step))
        

    # triggers when the position of the timestep indicator is finalized on sim_status_canvas (when indicator is unclicked or mouse leaves sim_status_canvas):
    def unclick_adjust_timestep(self, event):
        # adjust indicator to be fully at a step, color cells accordingly, and get values for new step:
        step = round(info.max_timestep*(info.ind_x-info.indicator_dims[0])/(info.indicator_dims[1]-info.indicator_dims[0]))
        self.set_indicator_position(step)
        self.color_step(step)
        info.timestep = step
        info.step_info = self.get_step_info(info.timestep, ['states'] + info.props_list)
        # remove binding from sim_status_canvas:
        self.sim_status_canvas.unbind('<Motion>')
        self.sim_status_canvas.unbind('<ButtonRelease-1>')
        self.sim_status_canvas.unbind('<Leave>')
        # reset current x:
        info.ind_x = None
        # update cell_info if applicable:
        if info.view_cell is not None:
            self.write_cell_info()
        

    # adjusts timestep to reflect text entered in step_entry (if possible):
    def enter_adjust_timestep(self, event):
        # get step:
        step = self.step_entry.get().strip()
        if len(step) == 0:
            self.step_entry.insert(0, str(info.timestep))
        elif step != str(info.timestep):
            if all(x.isdigit() for x in step):
                step = int(step)
                if step > info.max_timestep:
                    step = info.max_timestep
                    self.step_entry.delete(0, 'end')
                    self.step_entry.insert(0, str(info.max_timestep))
                self.set_indicator_position(step)
                info.timestep = step
                self.color_step(step)
                info.step_info = self.get_step_info(info.timestep, ['states'] + info.props_list)
            else:
                self.step_entry.delete(0, 'end')
                self.step_entry.insert(0, str(info.timestep))
        # update cell_info if applicable:
        if info.view_cell is not None:
            self.write_cell_info()


    # scrolls canvas cell_info:
    def scroll_cell_info(self, event):
        if self.cell_info.yview() != (0.0, 1.0):
            self.cell_info.yview_scroll(ceil(-0.01*event.delta), 'units')
            

    # writes information about cell assigned as info.view_cell into cell_info; assumes view_cell is not None
    def write_cell_info(self):
        self.cell_info.delete('all')
        
        # shape index:
        self.cell_info.create_text(5, 0, text = 'shape index: ' + str(info.view_cell), anchor = 'nw')
        # shape center and theta:
        shape_x, shape_y, shape_theta = info.shapes_list[info.view_cell]
        self.cell_info.create_text(5, 15, text = 'shape center: [' + str(shape_x) + ', ' + str(shape_y) + ']; theta: ' + str(shape_theta) + '°', anchor = 'nw')
        
        # number of neighbors and list of neighbors:
        neighbor_list = [n for n in info.neighbors_list[info.view_cell] if n is not None]
        self.cell_info.create_text(5, 30, text = 'neighbors: ' + str(len(neighbor_list)), anchor = 'nw')
        neighbor_text = wrap(str(neighbor_list), 50)
        y = 45
        for k in neighbor_text:
            self.cell_info.create_text(5, y, text = k, anchor = 'nw')
            y = y + 15

        # state of shape:
        self.cell_info.create_text(5, y, text = 'state: ' + info.step_info[info.view_cell]['states'], fill = 'purple', anchor = 'nw')
        
        # property values of shape:
        if len(info.props_list) > 0:
            for p in range(0, len(info.props_list)):
                y = y + 15
                prop = info.props_list[p]
                self.cell_info.create_text(5, y, text = prop + ': ' + str(info.step_info[info.view_cell][prop]), fill = 'purple', anchor = 'nw')

        # adjust scrollregion:
        self.cell_info.config(scrollregion = (0, 0, self.cell_info.winfo_width(), y+30))
        

    # displays information on cell_info about a clicked shape on sim_canvas:
    def show_val(self, event):
        if info.grid_mode == 'play_sim':
            # get cell:
            c = int(self.sim_canvas.gettags(self.sim_canvas.find_withtag('current')[0])[0])
            if c == info.view_cell:
                info.view_cell = None
                self.sim_canvas.itemconfig(info.shape_IDs[c], width = 1, outline = 'black')
                self.cell_info.delete('all')
                self.cell_info.create_text(5, 5, text = 'Click on a shape for information', font = ('Helvetica 10 italic'), anchor = 'nw')
                self.cell_info.config(scrollregion = (0, 0, self.cell_info.winfo_width(), self.cell_info.winfo_height()))
            else:
                if info.view_cell is not None:
                    self.sim_canvas.itemconfig(info.shape_IDs[info.view_cell], width = 1, outline = 'black')
                info.view_cell = c
                # color outline and raise to top layer:
                self.sim_canvas.tag_raise('current')
                self.sim_canvas.itemconfig(info.shape_IDs[c], width = 3, outline = 'firebrick1')
                # write cell_info:
                self.write_cell_info()



class save_or_load_popup(tk.Toplevel, info):
    def __init__(self, parent):
        super().__init__(parent)

        self.action = info.popup_content[0]
        self.content = info.popup_content[1]

        self.title('SODAsim: ' + self.action + ' simulation ' + self.content)
        self.geometry(str(info.save_sim_width) + 'x' + str(info.save_sim_height))
        self['background'] = info.back_col

        
        # SAVE_SIM_WIDGETS:

        # label for instructions:
        if self.action == 'save':
            if self.content == 'params':
                inst_text = 'To save current simulation parameters, enter a filename in the box below and click the \"Save\" button.'
            elif self.content == 'steps':
                inst_text = 'To save current simulation steps, enter a filename in the box below and click the \"Save\" button. (Note: simulation parameters must be saved separately on previous page.)'
            elif self.content == 'spreadsheet':
                inst_text = 'To save current simulation information as a spreadsheet, enter a filename in the box below and click the \"Save\" button.'
        elif self.action == 'load':
            if self.content == 'example':
                inst_text = 'To load example simulation parameters, choose an example below and click the \"Load\" button. ' \
                            'Adding, deleting, or reordering parameters may result in reset of dependent simulation parameters.'
            elif self.content == 'params':
                inst_text = 'To load saved simulation parameters, enter a filename in the box below and click the \"Load\" button. ' \
                            'Adding, deleting, or reordering parameters may result in reset of dependent simulation parameters.'
            elif self.content == 'steps':
                inst_text = 'To load saved simulation steps, enter a filename in the box below and click the \"Load\" button. Current simulation parameters must be equal to parameters used to generate steps.)'

        # frame for instructions:
        inst_frame = tk.Frame(self, background = info.back_col)
        inst_frame.grid(row = 0, column = 0, columnspan = 2, padx = (20,0), pady = (20,20), sticky = 'new')

        # label for instructions:
        inst = ttk.Label(
            inst_frame,
            text = inst_text,
            font = info.label_font,
            wraplength = info.save_sim_width - 40,
            background = info.back_col
        )
        inst.grid(row = 0, column = 0, sticky = 'w')
        self.update()
        inst_frame.config(width = info.save_sim_width-40, height = inst_frame.winfo_height())
        inst_frame.grid_propagate(0)
        
        
        # EXAMPLE SIM:

        # option menu for example simulation:
        self.example = StringVar()
        self.example.set('Choose an example simulation')
        self.example_menu = tk.OptionMenu(
            self,
            self.example,
            *[ex for ex in info.example_sims]
        )
        #self.example_menu.config(background = info.back_col)
        self.example_menu.config(font = info.label_font)
        self.nametowidget(self.example_menu.menuname).config(font = info.label_font)
        self.example_menu.grid(row = 1, column = 0, columnspan = 2, padx = (20,0), sticky = 'new')
        self.example_menu.grid_remove()

        # SAVED SIM:

        # entry for filename of saved content:
        self.given_file_entry = ttk.Entry(self, textvariable = '', width = 30)
        self.given_file_entry.grid(row = 2, column = 0, padx = (20,0), sticky = 'ew')
        self.given_file_entry.grid_remove()

        # label for file extension:
        if self.content == 'spreadsheet':
            file_ext = '.xlsx'
        else:
            file_ext = '.txt'
        self.ext = ttk.Label(
            self,
            text = file_ext,
            background = info.back_col
        )
        self.ext.grid(row = 2, column = 1, sticky = 'w')
        self.ext.grid_remove()

        # button for completing action:
        action_button = tk.Button(
            self,
            text = self.action[0].upper() + self.action[1:],
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.complete_action
        )
        action_button.grid(row = 3, column = 0, padx = (20,0), pady = (10,0), sticky = 'w')

        # label for note:
        self.note = ttk.Label(
            self,
            text = '',
            font = info.label_font,
            wraplength = info.save_sim_width - 40,
            background = info.back_col
        )
        self.note.grid(row = 4, column = 0, columnspan = 2, padx = (20,0), pady = (20,10), sticky = 'w')


        ####################################################################################################

        # display appropriate widgets:
        if self.content == 'example':
            self.example_menu.grid()
            self.example.set('Choose an example simulation')
        else:
            self.given_file_entry.grid()
            self.given_file_entry.focus_set()
            self.ext.grid()

        ####################################################################################################


    # assigns variable content and calls function that handles content:
    def complete_action(self):
        if self.action == 'save':
            if self.content == 'params':
                self.save_params()
            elif self.content == 'steps':
                self.save_steps()
            elif self.content == 'spreadsheet':
                self.save_spreadsheet()
        elif self.action == 'load':
            if self.content == 'example':
                self.load_example()
            elif self.content == 'params':
                self.load_params()
            elif self.content == 'steps':
                self.load_steps()
        

    # saves simulation parameters to given filename:
    def save_params(self):
        filename = self.given_file_entry.get().strip()

        # get and check filename:
        msg = ''
        if len(filename) == 0:
            msg = 'Enter a filename and click the \"Save\" button.'
        else:
            try:
                fid = open(filename + '.txt', 'x')
            except:
                msg = 'File already exists. Enter a different filename.'

        if len(msg) == 0:
            # save parameters:
            msg = 'Saving complete! You may exit this popup.'
        
            fid.write('# SODAsim (Step-by-step Operating Discrete Automaton Simulator)\n\n')
            fid.write('################################################################################\n\n')
            fid.write('Comments may be added in this section (file must be otherwise unaltered):\n\n\n')
            fid.write('################################################################################\n\n\n')

            lines = []

            # preset:
            lines.append('PRESET')
            lines.append('\t' + info.preset)
            # vertices:
            lines.append('VERTICES')
            for k in info.vertices:
                lines.append('\t[' + str(k[0]) + ', ' + str(k[1]) + ']')
            # neighbors:
            lines.append('NEIGHBORS')
            for k in info.neighbors:
                lines.append('\t[' + str(k[0]) + ', ' + str(k[1]) + ', ' + str(k[2]) + ']')
            # boundaries:
            lines.append('BOUNDARIES')
            for k in info.boundary:
                lines.append('\t' + ', '.join(['[' + str(b[0]) + ', ' + str(b[1]) + ']' for b in k]))
            # inverse boundaries:
            if len(info.inverse_boundary) > 0:
                lines.append('INVERSE BOUNDARIES')
                for k in info.inverse_boundary:
                    lines.append('\t' + ', '.join(['[' + str(b[0]) + ', ' + str(b[1]) + ']' for b in k]))
            # states and colors:
            lines.append('STATES')
            for k in info.states:
                lines.append('\t' + k + ': ' + info.states[k])
            # state coordinates:
            lines.append('STATE COORDINATES')
            for k in info.states:
                lines.append('\t' + k + ': [' + str(info.state_coords[k][0]) + ', ' + str(info.state_coords[k][1]) + ']')
            # state transitions:
            lines.append('STATE TRANSITIONS')
            if len(info.trans) == 0:
                lines.append('\t~')
            else:
                for k0 in info.trans:
                    for kf in info.trans[k0]:
                        lines.append('\t' + k0 + ' -> ' + kf + ': ' + info.trans[k0][kf])
            # list of properties:
            lines.append('PROPERTIES')
            if len(info.props_list) == 0:
                lines.append('\t~')
            else:
                lines.append('\t' + ', '.join(info.props_list))
            # if there are properties, give property information:
            if len(info.props_list) > 0:
                # initial property values:
                lines.append('INITIAL PROPERTY VALUES')
                for k in info.states:
                    lines.append('\t' + k)
                    for p in info.props_list:
                        lines.append('\t\t' + p + ': ' + info.init_props[k][p])
                # transition property values:
                if len(info.trans) > 0:
                    lines.append('TRANSITION PROPERTY VALUES')
                    for k0 in info.trans:
                        for kf in info.trans[k0]:
                            lines.append('\t' + k0 + ' -> ' + kf)
                            for p in info.props_list:
                                lines.append('\t\t' + p + ': ' + info.trans_props[(k0, kf)][p])
                # delta property values:
                lines.append('DELTA PROPERTY VALUES')
                for k in info.states:
                    lines.append('\t' + k)
                    for p in info.props_list:
                        lines.append('\t\t' + p + ': ' + info.delta_props[k][p])
            # initial states of cells:
            lines.append('INITIAL SHAPE STATES')
            for k in info.states:
                lines.append('\t' + k + ': [' + ', '.join([str(c) for c in sorted(info.initial_states[k])]) + ']')

            # join lines and write hash of lines:
            hash_string = ''.join([line.strip() for line in lines])
            fid.write('FILE HASH: ' + sha256(b'{hash_string}').hexdigest() + '\n\n')
            info.params_file_hash = hash_string

            # write lines in file:
            for line in lines:
                fid.write(line + '\n')
            fid.close()

        # show that file has been saved:
        self.note.config(text = msg)


    # saves computed steps of simulation:
    def save_steps(self):
        filename = self.given_file_entry.get().strip()

        # get and check filename:
        msg = ''
        if len(filename) == 0:
            msg = 'Enter a filename and click the \"Save\" button.'
        else:
            if info.params_file_hash is None:
                msg = 'Simulation parameters must be saved before saving simulation steps. Use the <Back> button to save parameters on initial states page.'
            else:
                try:
                    fid = open(filename + '.txt', 'x')
                except:
                    msg = 'File already exists. Enter a different filename.'

        if len(msg) == 0:
            msg = 'Saving complete! You may exit this popup.'

            fid.write('# SODAsim (Step-by-step Operating Discrete Automaton Simulator)\n\n')
            fid.write('################################################################################\n\n')
            fid.write('Comments may be added in this section (file must be otherwise unaltered):\n\n\n')
            fid.write('################################################################################\n\n\n')

            # write down params_file_hash:
            fid.write('PARAMETERS FILE HASH: ' + info.params_file_hash + '\n\n')

            # copy contents of 'STEPS.txt' file into given filename:
            steps_fid = open('STEPS.txt', 'r')
            steps_fid.seek(0, 0)
            done = False
            while not done:
                line = steps_fid.readline()
                if len(line) == 0:
                    done = True
                else:
                    fid.write(line)
            steps_fid.seek(0, 2)
            steps_fid.close()

            # close file:
            fid.close()
            
        # show message:
        self.note.config(text = msg)


    # saves spreadsheet of computed steps of simulation:
    def save_spreadsheet(self):
        filename = self.given_file_entry.get().strip()

        # get and check filename:
        msg = ''
        if len(filename) == 0:
            msg = 'Enter a filename and click the \"Save\" button.'
        else:
            try:
                fid = open(filename + '.xlsx', 'x')
            except:
                msg = 'File already exists. Enter a different filename.'

        if len(msg) == 0:
            msg = 'Saving complete! You may exit this popup.'

            category_rows = {'states' : 3}
            for p in range(0, len(info.props_list)):
                prop = info.props_list[p]
                category_rows[prop] = 3 + (info.num_cells+3)*(p+1)
            
            # CREATE SPREADSHEET:
            workbook = openpyxl.Workbook()
            workbook_sheet = workbook.active
            workbook_sheet.cell(row = 1, column = 1).value = 'Simulation information'
            
            # write headers:
            for category in category_rows:
                category_row = category_rows[category]
                workbook_sheet.cell(row = category_row, column = 1).value = category
                workbook_sheet.cell(row = category_row, column = 2).value = 'step'
                workbook_sheet.cell(row = category_row+1, column = 1).value = 'unit'
                for s in range(0, info.max_timestep+1):
                    workbook_sheet.cell(row = category_row+1, column = s+2).value = s
                for c in range(0, info.num_cells):
                    workbook_sheet.cell(row = category_row+2+c, column = 1).value = c

            # open 'STEPS.txt':
            fid = open('STEPS.txt', 'r')
            fid.seek(0, 0)
            # skip a couple lines:
            line = fid.readline()
            line = fid.readline()
            # write contents:
            done = False
            step = -1
            while not done:
                line = fid.readline()
                if len(line) == 0:
                    done = True
                else:
                    if 'STEP' in line:
                        step = step + 1
                        col = step + 2
                    else:
                        category = line[0:line.index(':')]
                        category_row = category_rows[category]
                        if category == 'states':
                            vals = [info.states_list[int(k)] for k in line[line.index(':')+2:].split(', ')]
                        else:
                            vals = [float(k) for k in line[line.index(':')+2:].split(', ')]
                        for v in range(0, info.num_cells):
                            workbook_sheet.cell(row = category_row+2+v, column = step+2).value = vals[v]

            # save spreadsheet:
            workbook.save(filename + '.xlsx')

            # close 'STEPS.txt':
            fid.close()

        # show message:
        self.note.config(text = 'Saving complete! You may exit this popup.')
            

    # loads parameters of an example simulation:   
    def load_example(self):
        example = self.example.get()
        if example == 'Choose an example simulation':
            self.note.config(text = 'Choose an example simulation from the menu above.')
        else:
            self.given_file_entry.delete(0, 'end')
            self.given_file_entry.insert(0, info.example_sims[self.example.get()][0:-4])
            self.load_params()
    

    # loads parameters of a saved simulation:
    def load_params(self):
        self.note.config(text = 'Loading...')
        self.update()
        
        # get and check filename:
        filename = self.given_file_entry.get().strip()
        
        msg = ''
        if len(filename) == 0:
            msg = 'Enter a filename and click the \"Load\" button.'
        else:
            try:
                fid = open(filename + '.txt', 'r')
                # get content lines of file:
                lines = fid.readlines()
                lines = [line.strip() for line in lines]
                lines = [line for line in lines if len(line) > 0]
                fid.close()

                # check for file hash line:
                file_hash_idx = [k for k in range(0, len(lines)) if 'FILE HASH:' in lines[k]]
                if len(file_hash_idx) == 0:
                    msg = 'Cannot locate file hash. Files must not be altered outside of comment section.'
                else:
                    file_hash_idx = file_hash_idx[0]
                    given_file_hash = lines[file_hash_idx][11:]
                    lines = lines[file_hash_idx+1:]
                    hash_string = ''.join(lines)
                    actual_file_hash = sha256(b'{hash_string}').hexdigest()
                    if given_file_hash != actual_file_hash:
                        msg = 'Contents of file have been altered; files must not be altered outside of comment section.'
                    else:
                        info.params_file_hash = given_file_hash
            except:
                msg = 'File does not exist. Verify location of file or enter a different filename.'

        if len(msg) == 0:
            msg = 'Loading complete! You may exit this popup.'

            # edit content within page class:
            info.page_instance.manage_data(['must propagate', 'clear initial states'])

            # make list of line numbers of contents:
            contents = ['PRESET', 'VERTICES', 'NEIGHBORS', 'BOUNDARIES', 'INVERSE BOUNDARIES',
                        'STATES', 'STATE COORDINATES', 'STATE TRANSITIONS',
                        'PROPERTIES', 'INITIAL PROPERTY VALUES', 'TRANSITION PROPERTY VALUES', 'DELTA PROPERTY VALUES',
                        'INITIAL SHAPE STATES']
            content_lines = []
            for content in contents:
                if content in lines:
                    content_lines.append([content, [lines.index(content)+1, None]])
            for k in range(0, len(content_lines)-1):
                content_lines[k][1][1] = content_lines[k+1][1][0]-2
            content_lines[-1][1][1] = len(lines)-1

            # get content and assign to variables in info:
            for C in range(0, len(content_lines)):
                content = content_lines[C][0]
                L1, L2 = content_lines[C][1]

                if content == 'PRESET':
                    info.preset = lines[L1]

                elif content == 'VERTICES':
                    info.vertices = []
                    L = L1
                    while L <= L2:
                        matches = re.findall('\[(.*?), (.*?)\]', lines[L])
                        pt = [float(k) for k in matches[0]]
                        info.vertices.append(pt)
                        L = L + 1

                elif content == 'NEIGHBORS':
                    info.neighbors = []
                    L = L1
                    while L <= L2:
                        matches = re.findall('\[(.*?), (.*?), (.*?)\]', lines[L])
                        pt = [float(k) for k in matches[0]]
                        info.neighbors.append(pt)
                        L = L + 1

                elif content == 'BOUNDARIES':
                    info.boundary = []
                    L = L1
                    while L <= L2:
                        matches = re.findall('\[(.*?), (.*?)\]', lines[L])
                        bound = [[float(match[0]), float(match[1])] for match in matches]
                        info.boundary.append(bound)
                        L = L + 1

                elif content == 'INVERSE BOUNDARIES':
                    info.inverse_boundary = []
                    L = L1
                    while L <= L2:
                        if lines[L] != '~':
                            matches = re.findall('\[(.*?), (.*?)\]', lines[L])
                            bound = [[float(match[0]), float(match[1])] for match in matches]
                            info.inverse_boundary.append(bound)
                        L = L + 1

                elif content == 'STATES':
                    info.states = {}
                    L = L1
                    while L <= L2:
                        matches = re.findall('(.*?): (.*)$', lines[L])
                        state, col = matches[0]
                        info.states[state] = col
                        L = L + 1
                    info.states_list = [state for state in info.states]

                elif content == 'STATE COORDINATES':
                    info.state_coords = {}
                    L = L1
                    while L <= L2:
                        matches = re.findall('(.*?): \[(.*?), (.*?)\]', lines[L])
                        state, X, Y = matches[0][0], int(matches[0][1]), int(matches[0][2])
                        info.state_coords[state] = [X, Y]
                        L = L + 1

                elif content == 'STATE TRANSITIONS':
                    info.trans = {}
                    L = L1
                    while L <= L2:
                        matches = re.findall('(.*?) -> (.*?): (.*)$', lines[L])
                        if len(matches) > 0:
                            state_init, state_final, expr = matches[0]
                            if state_init not in info.trans:
                                info.trans[state_init] = {}
                            info.trans[state_init][state_final] = expr.strip()
                        L = L + 1

                elif content == 'PROPERTIES':
                    props = lines[L1].split(', ')
                    props = [prop for prop in props if prop != '~']
                    info.props_list = props

                elif content == 'INITIAL PROPERTY VALUES':
                    info.init_props = {}
                    L = L1
                    while L <= L2:
                        if ':' in lines[L]:
                            matches = re.findall('(.*?): (.*)$', lines[L])
                            prop = matches[0][0]
                            expr = matches[0][1].strip()
                            info.init_props[state][prop] = expr
                            L = L + 1
                        else:
                            state = lines[L]
                            info.init_props[state] = {}
                            L = L + 1

                elif content == 'TRANSITION PROPERTY VALUES':
                    info.trans_props = {}
                    L = L1
                    while L <= L2:
                        if '->' in lines[L]:
                            matches = re.findall('(.*?) -> (.*)$', lines[L])
                            trans = (matches[0][0], matches[0][1])
                            info.trans_props[trans] = {}
                            L = L + 1
                        else:
                            matches = re.findall('(.*?): (.*)$', lines[L])
                            prop = matches[0][0]
                            expr = matches[0][1].strip()
                            info.trans_props[trans][prop] = expr
                            L = L + 1

                elif content == 'DELTA PROPERTY VALUES':
                    info.delta_props = {}
                    L = L1
                    while L <= L2:
                        if ':' in lines[L]:
                            matches = re.findall('(.*?): (.*)$', lines[L])
                            prop = matches[0][0]
                            expr = matches[0][1].strip()
                            info.delta_props[state][prop] = expr
                            L = L + 1
                        else:
                            state = lines[L]
                            info.delta_props[state] = {}
                            L = L + 1

                elif content == 'INITIAL SHAPE STATES':
                    info.initial_states = {}
                    L = L1
                    while L <= L2:
                        matches = re.findall('(.*?): \[(.*?)\]', lines[L])
                        state = matches[0][0]
                        if len(matches[0][1]) == 0:
                            cells = []
                        else:
                            cells = [int(k) for k in matches[0][1].split(', ')]
                        info.initial_states[state] = cells
                        L = L + 1

                if len(info.props_list) == 0:
                    info.init_props = {state : {} for state in info.states_list}
                    info.delta_props = {state : {} for state in info.states_list}
                    info.trans_props = {}
                    for state_init in info.trans:
                        for state_final in info.trans[state_init]:
                            info.trans_props[(state_init, state_final)] = {}

                # edit content within page class:
                info.page_instance.preset.set(info.preset)
            
        # display message:
        self.note.config(text = msg)


    # loads saved steps of a simulation:
    def load_steps(self):
        self.note.config(text = 'Loading...')
        self.update()
        
        msg = ''

        # check that a filename has been entered:
        filename = self.given_file_entry.get().strip()
        
        if len(filename) == 0:
            msg = 'Enter a filename and click the \"Load\" button.'
        # check that filename is valid:
        if len(msg) == 0:
            try:
                fid = open(filename + '.txt', 'r')
            except:
                msg = 'File does not exist. Verify location of file or enter a different filename.'
        # check that params_file_hash corresponds to one saved:
        if len(msg) == 0:
            fid.seek(0, 0)
            # parse past comments section:
            dividers = 0
            while len(msg) == 0 and dividers < 2:
                line = fid.readline()
                if len(line) == 0:
                    msg = 'Files must not be altered outside of comment section. Please check that this is the correct file.'
                elif '#'*80 in line:
                    dividers = dividers + 1
            # find and check params_file_hash:
            found = False
            while len(msg) == 0 and not found:
                line = fid.readline()
                if len(line) == 0:
                    msg = 'Cannot locate parameters file hash. Please check that this is the correct file.'
                elif 'PARAMETERS FILE HASH:' in line:
                    found = True
                    given_params_file_hash = line.strip()[22:]
                    if given_params_file_hash != info.params_file_hash:
                        msg = 'Simulation parameters used to generate steps do not match current parameters. Please check that this is the correct file.'

        # load simulation steps from file:
        if len(msg) == 0:
            # clear simulation:
            info.page_instance.manage_data(['clear sim'])
            info.grid_mode = 'sim'
            info.page_instance.set_grid_mode()

            # open 'STEPS.txt' to copy contents into:
            steps_fid = open('STEPS.txt', 'w')

            # move to step 0:
            done = False
            while len(msg) == 0 and not done:
                step_len = steps_fid.tell()
                line = fid.readline()
                if len(line) == 0:
                    msg = 'Cannot find simulation steps data within file. Please check that this is the correct file.'
                elif 'STEP 0:' in line:
                    done = True
                    info.step_lines[0] = step_len
                    steps_fid.write('STEP 0:\n')
            
        # parse contents:
        if len(msg) == 0:
            try:
                info.state_counts = {state : [] for state in info.states_list}
                info.prop_means = {state : {prop : [] for prop in info.props_list} for state in info.states_list}
                prop_vals = {k : {p : None} for p in info.props_list for k in range(0, info.num_cells)}
                
                done = False
                step = 0
                while not done:
                    step_len = steps_fid.tell()
                    line = fid.readline()
                    if len(line) == 0:
                        done = True
                    else:
                        line = line.strip()
                        # copy line to STEPS.txt:
                        steps_fid.write(line + '\n')
                        # load contents:
                        if 'STEP' in line:
                            step = int(line[5:-1])
                            info.step_lines[step] = step_len
                            prop_vals = {c : {prop : 0 for prop in info.props_list} for c in range(0, info.num_cells)}
                        elif 'states:' in line:
                            state_list = [int(k) for k in line[8:].split(', ')]
                            state_lists = {info.states_list[s] : [k for k in range(0, len(state_list)) if state_list[k] == s] for s in range(0, len(info.states_list))}
                            for state in info.states_list:
                                info.state_counts[state].append(len(state_lists[state]))
                        else:
                            prop = line[0:line.index(':')]
                            p_vals = [float(k) for k in line[line.index(':')+1:].split(', ')]
                            for state in info.states_list:
                                vals = [p_vals[k] for k in state_lists[state]]
                                if len(vals) == 0:
                                    info.prop_means[state][prop].append(None)
                                else:
                                    info.prop_means[state][prop].append(sum(vals)/len(vals))

                # set max_timestep:
                info.max_timestep = step             
                # assign prev_props:              
                info.prev_props = prop_vals
                # set step_props to None:
                info.step_props = {s : {p : None for p in info.props_list} for s in range(0, info.num_cells)}
                # assign prev_states:
                info.prev_states = {s : info.states_list[state_list[s]] for s in range(0, info.num_cells)}
                # set step_states to None:
                info.step_states = {s : None for s in range(0, info.num_cells)}

            except:
                msg = 'Cannot parse given steps file. Files must not be altered outside of comment section.'

            # close steps file:
            steps_fid.close()

        # close loaded file:
        fid.close()


        # VERIFY INFORMATION: info.step_lines, info.state_counts, info.prop_means
        # check that all steps are present in step_lines:
        if not all(k in info.step_lines for k in range(0, info.max_timestep+1)):
            msg = 'Step(s) missing from file. Files must not be altered outside of comment section. 1'
        # check that all steps are present in state_counts for each state:
        elif any(len(info.state_counts[state]) != info.max_timestep+1 for state in info.states_list):
            msg = 'State information missing from step(s). Files must not be altered outside of comment section. 2'
        # check that all shapes have been counted at each step of state_counts:
        elif any(sum(info.state_counts[state][k] for state in info.states_list) != info.num_cells for k in range(0, info.max_timestep+1)):
            msg = 'State information missing for step(s). Files must not be altered outside of comment section. 3'
        # check that all steps are present in prev_props:
        elif any(info.prev_props[k][p] is None for p in info.props_list for k in range(0, info.num_cells)):
            msg = 'Step(s) missing from file. Files must not be altered outside of comment section. 4'
        # check that all steps are present in prop_means for all states and all properties:
        elif any(len(info.prop_means[state][p]) != info.max_timestep+1 for p in info.props_list for state in info.states_list):
            msg = 'Step(s) missing from file. Files must not be altered outside of comment section. 5'

        # display message:
        if len(msg) == 0:
            msg = 'Loading complete! You may exit this popup.' 
        self.note.config(text = msg)



class functions_page(tk.Toplevel, info):
    def __init__(self, parent):
        super().__init__(parent)
        self.title('SODAsim keywords and functions')

        self.geometry(str(info.canvas_dim+62) + 'x' + str(info.canvas_dim+40))
        self['background'] = info.back_col


        # FUNCTIONS_PAGE WIDGETS:

        # scrollbar for functions_canvas:
        y_scroll = tk.Scrollbar(self, orient = 'vertical')
        y_scroll.grid(row = 0, column = 1, padx = (5,0), pady = (20,0), sticky = 'ns')
        # functions_canvas:
        self.functions_canvas = tk.Canvas(
            self,
            width = info.canvas_dim,
            height = info.canvas_dim,
            background = 'white',
            yscrollcommand = y_scroll.set,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.functions_canvas.grid(row = 0, column = 0, padx = (20,0), pady = (20,0), sticky = 'nw')
        y_scroll.config(command = self.functions_canvas.yview)
        y_scroll.bind('MouseWheel>', self.scroll_image)
        self.functions_canvas.bind('<MouseWheel>', self.scroll_image)


        ####################################################################################################

        # show images:
        self.popup_img = tk.PhotoImage(file = info.popup_image)
        self.functions_canvas.create_image(0, 0, image = self.popup_img, anchor = 'nw')
        self.functions_canvas.config(scrollregion = (0, 0, info.canvas_dim-22, self.popup_img.height()))
        self.update()

        ####################################################################################################


    def scroll_image(self, event):
        self.functions_canvas.yview_scroll(ceil(-0.01*event.delta), 'units')



class summary_page(tk.Toplevel, info):
    def __init__(self, parent):
        super().__init__(parent)
        self.title('SODAsim summary')

        self.geometry(str(info.summary_width) + 'x' + str(info.summary_height))
        self['background'] = info.back_col

        # make window non-resizable:
        self.resizable(False, False)
        
        
        # SUMMARY WIDGETS:

        # option menu for graph:
        self.graph = StringVar()
        self.graph.set('Select graph content')
        self.graph.trace('w', self.new_graph)
        self.graph_menu = tk.OptionMenu(
            self,
            self.graph,
            *['states']
        )
        self.graph_menu.config(font = info.label_font)
        self.nametowidget(self.graph_menu.menuname).config(font = info.label_font)
        self.graph_menu.grid(row = 0, column = 0, columnspan = 2, padx = (20,0), pady = (20,0), sticky = 'nw')

        # frame for graph:
        self.graph_frame = tk.Frame(self, background = info.back_col)
        self.graph_frame.grid(row = 1, column = 0, columnspan = 2, padx = (20,0), pady = (20,0), sticky = 'new')
        self.graph_frame.grid_remove()

        # frame for axes adjustment:
        self.axes_frame = tk.LabelFrame(self, text = 'Axes', font = info.label_font, borderwidth = 5, background = info.back_col)
        self.axes_frame.grid(row = 2, column = 0, padx = (20,0), pady = (20,0), sticky = 'nw')
        self.axes_frame.grid_remove()

        # frame for displaying clicked point information:
        self.point_frame = tk.LabelFrame(self, text = 'Clicked point', font = info.label_font, borderwidth = 5, background = info.back_col)
        self.point_frame.grid(row = 2, column = 1, padx = (20,0), pady = (20,0), sticky = 'nw')
        self.point_frame.grid_remove()


        # GRAPH_FRAME WIDGETS:

        # graph title:
        self.graph_title = ttk.Label(
            self.graph_frame,
            text = '',
            font = ('Helvetica 14'),
            background = info.back_col
        )
        self.graph_title.grid(row = 0, column = 0, columnspan = 3, pady = (0,10), sticky = 'w')

        # vertical scrollbar for graph canvas and y_canvas:
        self.y_scroll = ttk.Scrollbar(self.graph_frame, orient = 'vertical')
        self.y_scroll.grid(row = 1, column = 0, sticky = 'ns')

        # horizontal scrollbar for graph canvas and y_canvas:
        self.x_scroll = ttk.Scrollbar(self.graph_frame, orient = 'horizontal')
        self.x_scroll.grid(row = 3, column = 2, pady = (5, 0), sticky = 'ew')

        # y axis labels canvas:
        self.y_canvas = tk.Canvas(
            self.graph_frame,
            width = info.summary_labels_dim,
            height = info.summary_graph_height,            
            background = info.back_col,
            yscrollcommand = self.y_scroll.set,
            yscrollincrement = 1,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.y_canvas.grid(row = 1, column = 1, sticky = 'nw')

        # x axis labels canvas:
        self.x_canvas = tk.Canvas(
            self.graph_frame,
            width = info.summary_graph_width,
            height = info.summary_labels_dim,           
            background = info.back_col,
            xscrollcommand = self.x_scroll.set,
            xscrollincrement = 1,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.x_canvas.grid(row = 2, column = 2, sticky = 'nw')

        # graph_canvas:
        self.graph_canvas = tk.Canvas(
            self.graph_frame,
            width = info.summary_graph_width,
            height = info.summary_graph_height,            
            background = info.canvas_col,
            xscrollcommand = self.x_scroll.set,
            xscrollincrement = 1,
            yscrollcommand = self.y_scroll.set,
            yscrollincrement = 1,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.graph_canvas.grid(row = 1, column = 2, sticky = 'nw')

        # configure scrollbars:
        self.x_scroll.config(command = self.summary_x_scroll)
        self.y_scroll.config(command = self.summary_y_scroll)


        # AXES_FRAME WIDGETS:

        # minimum label:
        label = ttk.Label(
            self.axes_frame,
            text = 'min',
            background = info.back_col
        )
        label.grid(row = 0, column = 1, padx = (20,0), sticky = 'w')

        # maximum label:
        label = ttk.Label(
            self.axes_frame,
            text = 'max',
            background = info.back_col
        )
        label.grid(row = 0, column = 2, padx = (20,0), sticky = 'w')

        # increments label:
        label = ttk.Label(
            self.axes_frame,
            text = 'gridlines',
            background = info.back_col
        )
        label.grid(row = 0, column = 3, padx = (20,0), sticky = 'w')

        # x label:
        label = ttk.Label(
            self.axes_frame,
            text = 'x (steps)',
            background = info.back_col
        )
        label.grid(row = 1, column = 0, padx = (10,0), pady = (10,0), sticky = 'sw')

        # x minimum entry:
        self.x_min = ttk.Entry(self.axes_frame, textvariable = '', width = 12)
        self.x_min.grid(row = 1, column = 1, padx = (20,0), sticky = 'w')

        # x maximum entry:
        self.x_max = ttk.Entry(self.axes_frame, textvariable = '', width = 12)
        self.x_max.grid(row = 1, column = 2, padx = (20,0), sticky = 'w')

        # x increments entry:
        self.x_incr = ttk.Entry(self.axes_frame, textvariable = '', width = 12)
        self.x_incr.grid(row = 1, column = 3, padx = (20,10), sticky = 'w')

        # y label:
        label = ttk.Label(
            self.axes_frame,
            text = 'y (value)',
            background = info.back_col
        )
        label.grid(row = 2, column = 0, padx = (10,0), pady = (10, 0),sticky = 'sw')

        # y minimum entry:
        self.y_min = ttk.Entry(self.axes_frame, textvariable = '', width = 12)
        self.y_min.grid(row = 2, column = 1, padx = (20,0), sticky = 'w')

        # y maximum entry:
        self.y_max = ttk.Entry(self.axes_frame, textvariable = '', width = 12)
        self.y_max.grid(row = 2, column = 2, padx = (20,0), sticky = 'w')

        # y increments entry:
        self.y_incr = ttk.Entry(self.axes_frame, textvariable = '', width = 12)
        self.y_incr.grid(row = 2, column = 3, padx = (20,10), sticky = 'w')

        # adjust axes button:
        adjust_axes_button = tk.Button(
            self.axes_frame,
            text = 'Adjust axes',
            font = info.button_font,
            highlightbackground = info.back_col,
            command = self.adjust_axes
        )
        adjust_axes_button.grid(row = 4, column = 0, columnspan = 4, padx = (10,10), pady = (10,10), sticky = 'ew')


        # POINT_FRAME WIDGETS:

        # canvas for displaying information about clicked point:
        self.point_canvas = tk.Canvas(
            self.point_frame,
            width = info.point_canvas_width,
            height = info.point_canvas_height,            
            background = info.canvas_col,
            borderwidth = 0,
            highlightthickness = 0
        )
        self.point_canvas.grid(row = 1, column = 2, padx = (10, 10), pady = (10, 10), sticky = 'ne')


        ####################################################################################################
        
        # reset summary_axes to empty:
        info.summary_axes = {
            'set' : False,
            'x' : {'min' : None, 'max' : None, 'incr' : None, 'scale' : None},
            'y' : {'min' : None, 'max' : None, 'incr' : None, 'scale' : None}
        }

        ####################################################################################################


    # scrolls x_canvas and graph_canvas horizontally:
    def summary_x_scroll(self, *args):
        self.x_canvas.xview(*args)
        self.graph_canvas.xview(*args)
        

    # scrolls y_canvas and graph_canvas vertically:
    def summary_y_scroll(self, *args):
        self.y_canvas.yview(*args)
        self.graph_canvas.yview(*args)


    # calculates and assigns axes (if not set) for x_canvas, y_canvas, and graph_canvas and then graphs:
    def new_graph(self, *args):
        self.x_min.delete(0, 'end')
        self.x_max.delete(0, 'end')
        self.y_min.delete(0, 'end')
        self.y_max.delete(0, 'end')
        self.x_incr.delete(0, 'end')
        self.y_incr.delete(0, 'end')
        if not info.summary_axes['set']:
            self.calculate_axes()
        self.draw_summary()


    # takes in viewing parameters for graph_canvas, calculates axes, and graphs:
    def adjust_axes(self):
        self.calculate_axes()
        self.point_canvas.delete('all')
        self.draw_summary()
        info.summary_axes['set'] = True


    # checks viewing parameters for graph_canvas or assigns if left blank:
    def calculate_axes(self):
        # FIND MIN AND MAX VALUES:
        graph = self.graph.get()
        if graph == 'states': 
            min_val = 0
            max_val = max([max(info.state_counts[state]) for state in info.state_counts])
        elif graph in info.props_list:
            min_val = float('Inf')
            max_val = -float('Inf')
            for state in info.states:
                state_vals = [v for v in info.prop_means[state][graph] if v is not None]
                if len(state_vals) > 0:
                    min_val = min(min_val, min(state_vals))
                    max_val = max(max_val, max(state_vals))
        if min_val == max_val:
            min_val = min_val - 1
            max_val = max_val + 1


        # X AXIS BOUNDS:
        #   must both be int
        #   x_min < x_max
        x_min = self.x_min.get().strip()
        if len(x_min) == 0:
            x_min = 0
        else:
            try:
                x_min = int(ceil(float(x_min)))
                x_min = max(0, x_min)
            except:
                x_min = 0
        x_max = self.x_max.get().strip()
        if len(x_max) == 0:
            x_max = info.max_timestep
        else:
            try:
                x_max = int(ceil(float(x_max)))
            except:
                x_max = info.max_timestep

        if x_min >= x_max:
            x_min = 0
            x_max = max(1, info.max_timestep)

        # X INCREMENT:
        #   must be int
        x_incr = self.x_incr.get().strip()
        if len(x_incr) == 0:
            x_incr = info.max_timestep
        else:
            try:
                x_incr = int(ceil(float(x_incr)))
                x_incr = max(1, x_incr)
            except:
                x_incr = info.max_timestep
        
        
        # Y AXIS BOUNDS:
        #   must both be float
        #   y_min < y_max
        #   default to [min_val, max_val]
        y_min = self.y_min.get().strip()
        if len(y_min) == 0:
            y_min = min_val
        else:
            try:
                y_min = float(y_min)
            except:
                y_min = min_val
        y_max = self.y_max.get().strip()
        if len(y_max) == 0:
            y_max = max_val
        else:
            try:
                y_max = float(y_max)
            except:
                y_max = max_val

        if y_min >= y_max:
            if min_val < max_val:
                y_min = min_val
                y_max = max_val
            else:
                y_min = min_val-1
                y_max = max_val+1
            
        # Y INCREMENT:
        y_incr = self.y_incr.get().strip()
        if len(y_incr) == 0:
            y_incr = max_val-min_val
        else:
            try:
                y_incr = float(y_incr)
                if y_incr <= 0:
                    y_incr = max_val-min_val
            except:
                y_incr = max_val-min_val


        # add values to summary_axes:
        info.summary_axes['bounds'] = {
            'min' : min_val,
            'max' : max_val
        }
        info.summary_axes['x']['min'] = x_min
        info.summary_axes['x']['max'] = x_max
        info.summary_axes['x']['incr'] = x_incr
        
        info.summary_axes['y']['min'] = y_min
        info.summary_axes['y']['max'] = y_max
        info.summary_axes['y']['incr'] = y_incr
    

    # draws x_canvas, y_canvas, and graph_canvas:
    def draw_summary(self, *args):
        # add frames:
        self.graph_frame.grid()
        self.axes_frame.grid()
        self.point_frame.grid()

        # clear all canvases:
        self.graph_canvas.delete('all')
        self.x_canvas.delete('all')
        self.y_canvas.delete('all')

        # get subject of graph:
        graph = self.graph.get()

        # graph title:
        if graph == 'states':
            self.graph_title.config(text = 'Number of shapes in each state per step')
        elif graph in info.props_list:
            self.graph_title.config(text = 'Mean value of property <' + graph + '> per step in each state')

        # get dimensions of axes and scales:
        min_val = info.summary_axes['bounds']['min']
        max_val = info.summary_axes['bounds']['max']
        x_min = info.summary_axes['x']['min']
        x_max = info.summary_axes['x']['max']
        x_incr = info.summary_axes['x']['incr']
        y_min = info.summary_axes['y']['min']
        y_max = info.summary_axes['y']['max']
        y_incr = info.summary_axes['y']['incr']

        # insert axis parameters into appropriate entry boxes:
        self.x_min.delete(0, 'end')
        self.x_min.insert(0, str(round(x_min, 10)))
        self.x_max.delete(0, 'end')
        self.x_max.insert(0, str(round(x_max, 10)))
        self.x_incr.delete(0, 'end')
        self.x_incr.insert(0, str(round(x_incr, 10)))
        self.y_min.delete(0, 'end')
        self.y_min.insert(0, str(round(y_min, 10)))
        self.y_max.delete(0, 'end')
        self.y_max.insert(0, str(round(y_max, 10)))
        self.y_incr.delete(0, 'end')
        self.y_incr.insert(0, str(round(y_incr, 10)))

        # get lowest and highest values for axes:
        x_lowest = 0
        x_highest = max(x_max, info.max_timestep)
        y_lowest = min(y_min, min_val)
        y_highest = max(y_max, max_val)

        # get scales for x and y axes:
        x_scale = info.summary_graph_width/(x_max-x_min)
        y_scale = (info.summary_graph_height-40)/abs(y_max-y_min)

        # get total pixel dimensions:
        x_pix = int(x_scale*x_highest)
        y_pix = int(y_scale*(y_highest-y_lowest))


        # X CANVAS:
        # write 'steps' label:
        self.x_canvas.create_text(
            2, info.summary_labels_dim-2,
            text = 'steps',
            anchor = 'sw'
        )
        # write x_lowest label:
        self.x_canvas.create_text(
            0, 4,
            text = str(x_lowest),
            angle = 90,
            anchor = 'ne'
        )
        # write x_highest label (if necessary):
        if x_highest%x_incr != 0:
            self.x_canvas.create_text(
                x_pix, 4,
                text = str(x_highest),
                font = ('Helvetica 8'),
                angle = 90,
                anchor = 'se'
            )
        # write x increment labels and vertical gridlines:
        x = x_incr
        while x <= x_highest:
            x_canv = x_scale*x
            self.x_canvas.create_text(
                x_canv, 4,
                text = str(x),
                angle = 90,
                anchor = 'e'
            )
            self.graph_canvas.create_line(
                x_canv, 0,
                x_canv, y_pix+40,
                dash = (1, 1),
                width = 1
            )
            x = x + x_incr


        # Y CANVAS:
        # write y_lowest label (if necessary):
        if y_lowest%y_incr != 0:
            self.y_canvas.create_text(
                2, y_pix+20,
                text = self.get_display_float_text(y_lowest),
                font = ('Helvetica 8'),
                anchor = 'w'
            )
        # write y zero label (if necessary):
        if y_lowest <= 0 and y_highest >= 0:
            self.y_canvas.create_text(
                info.summary_labels_dim-2, y_scale*y_highest+20,
                text = '0',
                anchor = 'e'
            )
            # draw y zero line:
            self.graph_canvas.create_line(
                0, y_scale*y_highest+20,
                x_pix, y_scale*y_highest+20,
                fill = info.graph_col,
                width = 2
            )
        # write y_highest label (if necessary):
        if y_highest%y_incr != 0:
            self.y_canvas.create_text(
                2, 20,
                text = self.get_display_float_text(y_highest),
                font = ('Helvetica 8'),
                anchor = 'w'
            )

        # write y labels and draw horizontal gridlines:
        y = -y_incr
        while y >= y_lowest:
            y_canv = y_scale*(y_highest-y)+20
            self.y_canvas.create_text(
                info.summary_labels_dim-2, y_canv,
                text = self.get_display_float_text(y),
                anchor = 'e'
            )
            self.graph_canvas.create_line(
                0, y_canv,
                x_pix, y_canv,
                fill = info.graph_col,
                dash = (1, 1),
                width = 1
            )
            y = y - y_incr
            
        y = y_incr
        while y <= y_highest:
            y_canv = y_scale*(y_highest-y)+20
            self.y_canvas.create_text(
                info.summary_labels_dim-2, y_canv,
                text = self.get_display_float_text(y),
                anchor = 'e'
            )
            self.graph_canvas.create_line(
                0, y_canv,
                x_pix, y_canv,
                fill = info.graph_col,
                dash = (1, 1),
                width = 1
            )
            y = y + y_incr


        # DRAW VALUES:
        for state in info.states:
            col = info.states[state]

            pts_list = []
            for step in range(0, info.max_timestep+1):
                # get x pixel coordinate:
                x = x_scale*step
                # get y value:
                if graph == 'states':
                    y_val = info.state_counts[state][step]
                else:
                    y_val = info.prop_means[state][graph][step]
                # get y pixel coordinate:
                if y_val is None:
                    y = None
                else:
                    y = y_scale*(y_highest-y_val)+20

                # add to pts_list:
                if y is None:
                    pts_list.append(None)
                else:
                    pts_list.append([x, y])

            # graph line segments:
            for step in range(1, info.max_timestep+1):
                if pts_list[step-1] is not None and pts_list[step] is not None:
                    self.graph_canvas.create_line(
                        pts_list[step-1][0], pts_list[step-1][1],
                        pts_list[step][0], pts_list[step][1],
                        fill = col,
                        width = 1
                    )
            # graph points:
            for step in range(0, info.max_timestep+1):
                if pts_list[step] is not None:
                    x = pts_list[step][0]
                    y = pts_list[step][1]
                    point = self.graph_canvas.create_oval(
                        x-2, y-2,
                        x+2, y+2,
                        fill = col,
                        outline = col,
                        activefill = 'hotpink',
                        activeoutline = 'hotpink',
                        tags = (state + '-' + str(step))
                    )
                    self.graph_canvas.tag_bind(point, '<Button-1>', self.show_val)

        # adjust scrollregion:
        self.x_canvas.config(scrollregion = (0, 0, x_pix, info.summary_labels_dim))
        self.y_canvas.config(scrollregion = (0, 0, info.summary_labels_dim, y_pix+40))
        self.graph_canvas.config(scrollregion = (0, 0, x_pix, y_pix+40))

        # scroll to region given by axes:
        self.update()
        x_move = int(x_scale*x_min - self.graph_canvas.canvasx(0))
        y_move = int(y_scale*(y_highest-y_max) - self.graph_canvas.canvasy(0))
        self.x_canvas.xview_scroll(x_move, tk.UNITS)
        self.y_canvas.yview_scroll(y_move, tk.UNITS)
        self.graph_canvas.xview(tk.SCROLL, x_move, tk.UNITS)
        self.graph_canvas.yview(tk.SCROLL, y_move, tk.UNITS)
    
            
    # either displays state, step, and value of clicked point, or removes display if point was already clicked
    #   points have tag: (state-step)
    #   display X has tag 'X'
    def show_val(self, event):                
        obj = self.graph_canvas.find_withtag('current')[0]
        tags = self.graph_canvas.gettags(obj)

        # delete the contents of point_canvas:
        self.point_canvas.delete('all')
        # erase 'X':
        self.graph_canvas.delete('X')
        if 'X' not in tags:
            tag_info = tags[0].split('-')
            # get value:
            graph = self.graph.get()
            if graph == 'states':
                value = info.state_counts[tag_info[0]][int(tag_info[1])]
            else:
                value = round(info.prop_means[tag_info[0]][graph][int(tag_info[1])], 8)
            # write information in point_canvas:
            self.point_canvas.create_text(
                2, 2,
                text = 'step: ' + tag_info[1] + '\nstate: ' + tag_info[0] + '\nvalue: ' + str(value),
                anchor = 'nw'
            )
            # draw polygon X and bind to function show_val:
            X = self.graph_canvas.canvasx(event.x)
            Y = self.graph_canvas.canvasy(event.y)
            C = [X, Y]
            NE = [X+10, Y-10]
            NW = [X-10, Y-10]
            SW = [X-10, Y+10]
            SE = [X+10, Y+10]
            X_marker = self.graph_canvas.create_polygon(
                *[C, NE, C, NW, C, SW, C, SE],
                width = 2,
                fill = 'black',
                outline = 'black',
                activefill = 'hotpink',
                activeoutline = 'hotpink',
                tags = ('X')
            )
            self.graph_canvas.tag_bind(X_marker, '<Button-1>', self.show_val)
            self.graph_canvas.tag_raise('X')


    # makes label for numerical values on y_canvas:
    def get_display_float_text(self, n):
        # if n is int:
        if n%1 == 0:
            y_text = str(int(n))
        else:
            y_text = str(round(n, 10))

        return y_text


    

# main:
app = root()
app.mainloop()




        
