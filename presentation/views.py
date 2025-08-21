import io  # Used for handling I/O operations
import os
import shutil  # Used for file operations

import comtypes.client  # These are used to automate Microsoft Office applications
import cv2  # Used for real-time computer vision
import numpy as np
import win32com.client
from cvzone.HandTrackingModule import \
    HandDetector  # helps in detecting hands easily
from django.conf import settings  # Used for accessing Django settings
from django.http import (  # Used for handling HTTP responses
    HttpResponseNotFound, JsonResponse)
from django.shortcuts import (  # Used for rendering templates and redirecting
    get_object_or_404, redirect, render)
from django.views.generic import ListView  # Used for creating list views
from PIL import Image  # Used for image processing
from pptx import Presentation  # Used for handling PowerPoint files

from .forms import PresentationForm  # Used for handling forms
from .models import Presentation  # Used for handling database models

"""
Views for handling presentation management and gesture-controlled UI.
This module contains views and helper functions for uploading, converting,
and controlling PowerPoint presentations using hand gestures.
"""

# Constants for shape detection thresholds
SHAPE_DETECTION_THRESHOLDS = {
    'line': {'min_points': 2, 'angle_variance': 0.1},  # Minimum points and angle variance for line detection
    'circle': {'min_points': 10, 'circularity': 0.7},  # Points needed and circularity threshold for circles
    'rectangle': {'min_points': 4, 'area_ratio': 0.7},  # Points and area ratio for rectangle detection
    'triangle': {'min_points': 3, 'angle_min': 20, 'angle_max': 150},  # Angle constraints for triangles
    'square': {'min_points': 4, 'aspect_ratio': 0.8}  # Aspect ratio threshold for square detection
}

def point_to_line_distance(point, line_start, line_end):
    """
    Calculate the shortest distance from a point to a line segment.
    
    Args:
        point (tuple): (x, y) coordinates of the point
        line_start (tuple): Starting point of line segment
        line_end (tuple): Ending point of line segment
    
    Returns:
        float: Shortest distance from point to line segment
    """
    line_start = np.array(line_start)
    line_end = np.array(line_end)
    point = np.array(point)
    
    line_vec = line_end - line_start
    point_vec = point - line_start
    line_len = np.linalg.norm(line_vec)
    
    if line_len == 0:
        return np.linalg.norm(point_vec)
    
    proj = np.dot(point_vec, line_vec) / line_len
    proj = max(0, min(line_len, proj))
    
    closest = line_start + (proj / line_len) * line_vec
    return np.linalg.norm(point - closest)

def point_to_shape_distance(point, shape_type, params):
    """
    Calculate distance from a point to various geometric shapes.
    
    Args:
        point (tuple): (x, y) coordinates of the point
        shape_type (str): Type of shape ('vertical_line', 'rectangle', etc.)
        params (tuple): Shape-specific parameters
    
    Returns:
        float: Distance from point to the shape
    """
    point = np.array(point)
    
    if shape_type in ["vertical_line", "horizontal_line", "diagonal_line"]:
        return point_to_line_distance(point, params[0], params[1])
    
    elif shape_type == "rectangle":
        points = np.array(params)
        min_dist = float('inf')
        for i in range(4):
            dist = point_to_line_distance(point, points[i], points[(i+1)%4])
            min_dist = min(min_dist, dist)
        return min_dist
    
    elif shape_type == "square":
        x, y, w, h = map(int, params)
        points = [(x,y), (x+w,y), (x+w,y+h), (x,y+h)]
        min_dist = float('inf')
        for i in range(4):
            dist = point_to_line_distance(point, points[i], points[(i+1)%4])
            min_dist = min(min_dist, dist)
        return min_dist
    
    elif shape_type == "circle":
        center_x, center_y, radius = map(int, params)
        center = np.array([center_x, center_y])
        dist = abs(np.linalg.norm(point - center) - radius)
        return dist
    
    elif shape_type == "triangle":
        points = np.array(params)
        min_dist = float('inf')
        for i in range(3):
            dist = point_to_line_distance(point, points[i], points[(i+1)%3])
            min_dist = min(min_dist, dist)
        return min_dist
    
    return float('inf')

def convert_ppt_to_images(ppt_path, output_folder):
    """
    Convert PowerPoint presentation slides to images.
    
    Args:
        ppt_path (str): Path to PowerPoint file
        output_folder (str): Directory to save converted images
    
    Returns:
        bool: True if conversion successful, False otherwise
    """
    try:
        import pythoncom
        pythoncom.CoInitialize()  # Initialize COM
        
        # Create PowerPoint application
        powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        powerpoint.Visible = True
        
        # Open the presentation
        presentation = powerpoint.Presentations.Open(ppt_path)
        
        # Create output folder if it doesn't exist
        os.makedirs(output_folder, exist_ok=True)
        
        # Convert each slide to image
        for i in range(1, presentation.Slides.Count + 1):
            slide = presentation.Slides(i)
            image_path = os.path.join(output_folder, f"slide_{i:03d}.jpg")
            
            # Export slide as image
            slide.Export(image_path, "JPG")
        
        # Close presentation and quit PowerPoint
        presentation.Close()
        powerpoint.Quit()
        pythoncom.CoUninitialize()  # Cleanup COM
        
        return True
    except Exception as e:
        print(f"Error converting PPT: {str(e)}")
        # Fallback to basic conversion
        try:
            # Create a blank image for each slide
            img = np.ones((720, 1280, 3), dtype=np.uint8) * 255
            
            # Save at least one image
            output_path = os.path.join(output_folder, "slide_001.jpg")
            cv2.putText(img, "Slide 1", (50, 50), 
                       cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 0, 0), 2)
            cv2.imwrite(output_path, img)
            return True
        except Exception as e2:
            print(f"Fallback conversion failed: {str(e2)}")
            return False

def upload_presentation(request):
    """
    Handle presentation upload and conversion to images.
    
    Processes uploaded PowerPoint files, saves them to the database,
    and converts slides to images for display.
    """
    if request.method == 'POST':
        try:
            uploaded_file = request.FILES['file']
            title = request.POST.get('title', '')
            
            # If no title provided, use filename without extension
            if not title:
                title = os.path.splitext(uploaded_file.name)[0]
            
            # Validate file type
            if not uploaded_file.name.lower().endswith(('.ppt', '.pptx')):
                return render(request, 'presentation/upload.html', {
                    'error': 'Please upload a valid PowerPoint file (.ppt or .pptx)'
                })
            
            # Create presentation object
            presentation = Presentation.objects.create(
                title=title,
                file=uploaded_file
            )
            
            # Create destination folder if it doesn't exist
            dest_folder = os.path.join(settings.BASE_DIR, 'presentation', 'presentation')
            os.makedirs(dest_folder, exist_ok=True)
            
            # Convert PPT to images
            success = convert_ppt_to_images(presentation.file.path, dest_folder)
            
            if not success:
                # If conversion fails, create a test image
                test_image = np.ones((720, 1280, 3), dtype=np.uint8) * 255
                cv2.putText(test_image, f"Slide 1: {title}", (50, 50), 
                           cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 0, 0), 2)
                cv2.imwrite(os.path.join(dest_folder, "slide_001.jpg"), test_image)
            
            return redirect('presentation_list')
            
        except Exception as e:
            print(f"Error uploading presentation: {str(e)}")
            return render(request, 'presentation/upload.html', {
                'error': 'An error occurred while uploading the presentation. Please try again.'
            })
    else:
        return render(request, 'presentation/upload.html')

class PresentationListView(ListView):
    """Display list of uploaded presentations."""
    model = Presentation
    template_name = 'presentation/presentation_list.html'
    context_object_name = 'presentations'

def delete_presentation(request, pk):
    """
    Delete a presentation and its associated files.
    
    Args:
        pk (int): Primary key of presentation to delete
    """
    presentation = get_object_or_404(Presentation, pk=pk)
    if request.method == 'POST':
        # Delete the file from storage
        if presentation.file:
            if os.path.isfile(presentation.file.path):
                os.remove(presentation.file.path)
        # Delete from database
        presentation.delete()
        return redirect('presentation_list')
    return redirect('presentation_list')

def start_presentation(request, pk):
    presentation = get_object_or_404(Presentation, pk=pk)
    return render(request, 'presentation/start_presentation.html', {'presentation': presentation})

def detect_shape(points):
    """
    Detect and classify shapes from a sequence of points.
    
    Args:
        points (list): List of (x, y) coordinates
    
    Returns:
        tuple: (shape_type, shape_parameters) or None if no shape detected
    """
    if len(points) < 2:
        return None
    
    points = np.array(points)
    
    # Basic measurements
    x_coords = points[:, 0]
    y_coords = points[:, 1]
    x_min, y_min = np.min(points, axis=0)
    x_max, y_max = np.max(points, axis=0)
    width = x_max - x_min
    height = y_max - y_min
    center = np.mean(points, axis=0)

    # Calculate path properties
    path_length = sum(np.linalg.norm(points[i] - points[i-1]) for i in range(1, len(points)))
    area = cv2.contourArea(points.astype(np.float32))
    circularity = 4 * np.pi * area / (path_length * path_length) if area > 0 and path_length > 0 else 0

    # Line detection (vertical, horizontal, diagonal)
    if len(points) < 10 or (width < 20 or height < 20):
        if width < height/3:  # Vertical line
            x_avg = int(np.mean(x_coords))
            return "vertical_line", [(x_avg, int(y_min)), (x_avg, int(y_max))]
        if height < width/3:  # Horizontal line
            y_avg = int(np.mean(y_coords))
            return "horizontal_line", [(int(x_min), y_avg), (int(x_max), y_avg)]
        # Diagonal line
        return "diagonal_line", [(int(x_min), int(y_min)), (int(x_max), int(y_max))]

    # Circle detection
    if circularity > 0.6 and len(points) >= 10:
        radius = int(np.mean(np.linalg.norm(points - center, axis=1)))
        return "circle", (int(center[0]), int(center[1]), radius)

    # Triangle detection
    hull = cv2.convexHull(points.astype(np.float32))
    if len(hull) == 3 and cv2.contourArea(hull) > 100:
        return "triangle", hull.reshape(-1, 2).tolist()

    # Rectangle/Square detection
    rect = cv2.minAreaRect(points.astype(np.float32))
    box = cv2.boxPoints(rect)
    box = np.int0(box)
    
    # Check if it's a square
    rect_width, rect_height = rect[1]
    aspect_ratio = min(rect_width, rect_height) / max(rect_width, rect_height) if max(rect_width, rect_height) > 0 else 1
    
    if 0.85 <= aspect_ratio <= 1.15:
        size = max(width, height)
        x_center = int(x_min + width/2)
        y_center = int(y_min + height/2)
        half_size = int(size/2)
        return "square", (
            x_center - half_size,
            y_center - half_size,
            size,
            size
        )
    else:
        return "rectangle", box.tolist()

def delete_shape_at_point(annotations, point, threshold=30):
    """
    Delete shape closest to given point if within threshold distance.
    
    Args:
        annotations (list): List of shape annotations
        point (tuple): (x, y) coordinates of point
        threshold (int): Maximum distance for deletion
        
    Returns:
        bool: True if shape was deleted, False otherwise
    """
    min_dist = float('inf')
    shape_to_delete = None
    
    for i, annotation_group in enumerate(annotations):
        for j, annotation in enumerate(annotation_group):
            if isinstance(annotation, tuple) and len(annotation) == 2:
                shape_type, params = annotation
                dist = point_to_shape_distance(point, shape_type, params)
                if dist < min_dist and dist < threshold:
                    min_dist = dist
                    shape_to_delete = (i, j)
    
    if shape_to_delete:
        i, j = shape_to_delete
        del annotations[i][j]
        if not annotations[i]:
            del annotations[i]
        return True
    return False

def run_gesture_presentation(request, pk):
    """
    Main function for running gesture-controlled presentation.
    
    Handles camera input, gesture detection, shape drawing,
    and presentation navigation using hand gestures.
    
    Key gestures:
    - Left/Right hand: Navigate slides
    - Peace sign: Show pointer/highlight
    - Thumb + Index: Toggle drawing mode
    - Index finger: Draw shapes
    - Three fingers: Delete shapes
    
    Args:
        pk (int): Primary key of presentation to display
    """
    try:
        presentation = Presentation.objects.get(pk=pk)
        # Variables
        width, height = 1280, 720
        folderPath = os.path.join(settings.BASE_DIR, 'presentation', 'presentation')
        
        # Create presentation directory if it doesn't exist
        os.makedirs(folderPath, exist_ok=True)
        
        # Camera setup
        cap = cv2.VideoCapture(0)
        if not cap.isOpened():
            # Try different camera indices if 0 doesn't work
            for i in range(1, 5):
                cap = cv2.VideoCapture(i)
                if cap.isOpened():
                    break
        
        if not cap.isOpened():
            return render(request, 'presentation/error.html', {'error': 'Camera not found'})
        
        cap.set(3, width)
        cap.set(4, height)
        
        # Get list of presentation images
        pathImages = sorted([f for f in os.listdir(folderPath) if f.endswith(('.jpg', '.png', '.jpeg'))], key=len)
        
        if not pathImages:
            # If no images found, create a test image
            test_image = np.ones((720, 1280, 3), dtype=np.uint8) * 255
            cv2.putText(test_image, f"Slide {presentation.title}", (50, 50), 
                       cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 0, 0), 2)
            test_image_path = os.path.join(folderPath, f"{presentation.title}.jpg")
            cv2.imwrite(test_image_path, test_image)
            pathImages = [f"{presentation.title}.jpg"]
        
        # Variables
        imgNumber = 0
        hs, ws = int(120 * 1.2), int(213 * 1.2)
        gestureThreshold = 300
        buttonPressed = False
        buttonCounter = 0
        buttonDelay = 30
        annotations = [[]]
        annotationNumber = -1
        annotationStart = False
        drawing_points = []
        current_shape = None
        
        # Hand detector
        detector = HandDetector(detectionCon=0.8, maxHands=1)
        
        # Add new variables for highlighting
        highlightMode = False
        selectedShape = None
        highlightedShapes = []
        HIGHLIGHT_COLOR = (255, 255, 0)  # Yellow highlight
        HIGHLIGHT_THICKNESS = 4
        SELECTION_DISTANCE = 30  # Distance threshold for selection in pixels
    
        def point_to_line_distance(point, line_start, line_end):
            """Calculate distance from point to line segment"""
            line_start = np.array(line_start)
            line_end = np.array(line_end)
            point = np.array(point)
            
            # Vector from line start to end
            line_vec = line_end - line_start
            # Vector from line start to point
            point_vec = point - line_start
            # Length of line
            line_len = np.linalg.norm(line_vec)
            
            if line_len == 0:
                return np.linalg.norm(point_vec)
            
            # Project point vector onto line vector
            proj = np.dot(point_vec, line_vec) / line_len
            proj = max(0, min(line_len, proj))  # Clamp projection to line segment
            
            # Get closest point on line
            closest = line_start + (proj / line_len) * line_vec
            
            return np.linalg.norm(point - closest)
    
        def point_to_shape_distance(point, shape_type, params):
            """Calculate distance from point to shape"""
            point = np.array(point)
            
            if shape_type in ["vertical_line", "horizontal_line", "diagonal_line"]:
                return point_to_line_distance(point, params[0], params[1])
            
            elif shape_type == "rectangle":
                # For rectangle, check distance to each edge
                points = np.array(params)
                min_dist = float('inf')
                for i in range(4):
                    dist = point_to_line_distance(point, points[i], points[(i+1)%4])
                    min_dist = min(min_dist, dist)
                return min_dist
            
            elif shape_type == "square":
                x, y, w, h = map(int, params)
                points = [(x,y), (x+w,y), (x+w,y+h), (x,y+h)]
                min_dist = float('inf')
                for i in range(4):
                    dist = point_to_line_distance(point, points[i], points[(i+1)%4])
                    min_dist = min(min_dist, dist)
                return min_dist
            
            elif shape_type == "circle":
                center_x, center_y, radius = map(int, params)
                center = np.array([center_x, center_y])
                dist = abs(np.linalg.norm(point - center) - radius)
                return dist
            
            elif shape_type == "triangle":
                points = np.array(params)
                min_dist = float('inf')
                for i in range(3):
                    dist = point_to_line_distance(point, points[i], points[(i+1)%3])
                    min_dist = min(min_dist, dist)
                return min_dist
            
            return float('inf')
        
        # Add this variable with other initializations
        drawing_mode = False
        last_gesture = None
        deletion_cooldown = 0
        DELETION_COOLDOWN_FRAMES = 10  # Frames to wait between deletions
        is_drawing = False
        SHAPE_COMPLETION_MIN_POINTS = 5
    
        while True:
            success, img = cap.read()
            if not success:
                break
                
            img = cv2.flip(img, 1)
            pathFullImage = os.path.join(folderPath, pathImages[imgNumber])
            imgCurrent = cv2.imread(pathFullImage)
            
            if imgCurrent is None:
                imgCurrent = np.ones((720, 1280, 3), dtype=np.uint8) * 255
                cv2.putText(imgCurrent, f"Slide {imgNumber + 1}", (50, 50), 
                           cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 0, 0), 2)
            
            hands, img = detector.findHands(img)
            cv2.line(img, (0, gestureThreshold), (width, gestureThreshold), (0, 255, 0), 10)
            
            if hands and buttonPressed is False:
                hand = hands[0]
                fingers = detector.fingersUp(hand)
                cx, cy = hand['center']
                lmList = hand['lmList']
                
                # Constrain values for easier drawing
                xVal = int(np.interp(lmList[8][0], [width // 2, width], [0, width]))
                yVal = int(np.interp(lmList[8][1], [150, height - 150], [0, height]))
                indexFinger = xVal, yVal
                
                if cy <= gestureThreshold:  # If hand is at the height of the face
                    annotationStart = False
                    # Gesture 1 - Left
                    if fingers == [1, 0, 0, 0, 0]:
                        annotationStart = False
                        if imgNumber > 0:
                            buttonPressed = True
                            annotations = [[]]
                            annotationNumber = -1
                            imgNumber -= 1
                    
                    # Gesture 2 - Right
                    if fingers == [0, 0, 0, 0, 1]:
                        annotationStart = False
                        if imgNumber < len(pathImages) - 1:
                            buttonPressed = True
                            annotations = [[]]
                            annotationNumber = -1
                            imgNumber += 1
                
                # Gesture 3 - Show pointer and highlight (Peace sign)
                if fingers == [0, 1, 1, 0, 0]:
                    cv2.circle(imgCurrent, indexFinger, 12, (0, 0, 255), cv2.FILLED)
                    annotationStart = False
                    drawing_points = []
                    
                    # Check for shapes near the pointer
                    min_dist = float('inf')
                    closest_shape = None
                    
                    for i in range(len(annotations)):
                        for j in range(len(annotations[i])):
                            if isinstance(annotations[i][j], tuple) and len(annotations[i][j]) == 2:
                                shape_type, params = annotations[i][j]
                                dist = point_to_shape_distance(indexFinger, shape_type, params)
                                if dist < min_dist and dist < SELECTION_DISTANCE:
                                    min_dist = dist
                                    closest_shape = (i, j)
                    
                    if closest_shape is not None:
                        selectedShape = closest_shape
                        if selectedShape not in highlightedShapes:
                            highlightedShapes.append(selectedShape)
                
                # Gesture 4 - Start/Stop Drawing Mode (Thumb + Index)
                if fingers == [1, 1, 0, 0, 0]:
                    if last_gesture != "drawing_mode":
                        drawing_mode = not drawing_mode
                        drawing_points = []
                        last_gesture = "drawing_mode"
                        is_drawing = False
                
                # Drawing only works when in drawing mode
                elif drawing_mode and fingers == [0, 1, 0, 0, 0]:  # Index finger for drawing
                    if annotationStart is False:
                        annotationStart = True
                        annotationNumber += 1
                        annotations.append([])
                        drawing_points = []
                    
                    cv2.circle(imgCurrent, indexFinger, 12, (0, 0, 255), cv2.FILLED)
                    drawing_points.append(indexFinger)
                    
                    # Draw the current path
                    if len(drawing_points) > 1:
                        for i in range(1, len(drawing_points)):
                            cv2.line(imgCurrent, drawing_points[i-1], drawing_points[i], (0, 0, 255), 2)
                    
                    # Try to detect shape when enough points are collected
                    if len(drawing_points) >= 10:
                        shape = detect_shape(drawing_points)
                        if shape:
                            shape_type, params = shape
                            annotations[annotationNumber].append((shape_type, params))
                            drawing_points = []  # Reset points after shape detection
                            
                            # Draw the detected shape immediately
                            if shape_type in ["vertical_line", "horizontal_line", "diagonal_line"]:
                                cv2.line(imgCurrent, params[0], params[1], (0, 0, 255), 2)
                            elif shape_type == "circle":
                                cv2.circle(imgCurrent, (params[0], params[1]), params[2], (0, 0, 255), 2)
                            elif shape_type == "square":
                                x, y, w, _ = params
                                cv2.rectangle(imgCurrent, (x, y), (x+w, y+w), (0, 0, 255), 2)
                            elif shape_type == "rectangle":
                                cv2.drawContours(imgCurrent, [np.array(params)], 0, (0, 0, 255), 2)
                            elif shape_type == "triangle":
                                pts = np.array(params, np.int32)
                                cv2.polylines(imgCurrent, [pts], True, (0, 0, 255), 2)

                elif fingers == [0, 1, 1, 1, 0]:  # Three fingers for erasing
                    if annotations and annotationNumber >= 0:
                        annotations[annotationNumber] = []  # Clear current shape
                        annotationNumber -= 1  # Go back to previous shape
                        if annotationNumber < 0:
                            annotations = [[]]
                            annotationNumber = -1
                
                # Complete shape when drawing mode is active and peace sign is shown
                elif drawing_mode and fingers == [0, 1, 1, 0, 0] and is_drawing and len(drawing_points) > 1:
                    shape = detect_shape(drawing_points)
                    if shape:
                        shape_type, params = shape
                        annotations[annotationNumber].append((shape_type, params))
                    drawing_points = []
                    annotationStart = False
                    drawing_mode = False  # Exit drawing mode after shape completion
                
                # Delete shapes one by one (Three fingers)
                elif fingers == [0, 1, 1, 1, 0]:
                    if deletion_cooldown == 0:  # Only delete if cooldown is zero
                        if annotations and len(annotations) > 0:
                            # Find the last non-empty annotation group
                            while annotations and not annotations[-1]:
                                annotations.pop()
                            if annotations:
                                # Remove the last shape from the last group
                                if annotations[-1]:
                                    annotations[-1].pop()
                                # Remove empty groups
                                if not annotations[-1]:
                                    annotations.pop()
                                    annotationNumber = max(-1, annotationNumber - 1)
                        deletion_cooldown = DELETION_COOLDOWN_FRAMES  # Set cooldown
                
                else:
                    last_gesture = None
                    if not drawing_mode:
                        annotationStart = False
                        drawing_points = []

                # Update deletion cooldown
                if deletion_cooldown > 0:
                    deletion_cooldown -= 1

                # Gesture 5 - Quick Delete (Three fingers pointed)
                elif fingers == [0, 1, 1, 1, 0]:
                    if delete_shape_at_point(annotations, indexFinger):
                        buttonPressed = True
                        drawing_points = []

                # Gesture 6 - Highlight (Two fingers)
                elif fingers == [0, 1, 1, 0, 0]:
                    cv2.circle(imgCurrent, indexFinger, 12, (255, 255, 0), cv2.FILLED)
                    for i, annotation_group in enumerate(annotations):
                        for j, annotation in enumerate(annotation_group):
                            if isinstance(annotation, tuple) and len(annotation) == 2:
                                shape_type, params = annotation
                                if point_to_shape_distance(indexFinger, shape_type, params) < 30:
                                    if (i, j) not in highlightedShapes:
                                        highlightedShapes.append((i, j))
                                    break

            else:
                is_drawing = False
                if not drawing_mode:
                    drawing_points = []
                    annotationStart = False
            
            # Button pressed iteration
            if buttonPressed:
                buttonCounter += 1
                if buttonCounter > buttonDelay:
                    buttonCounter = 0
                    buttonPressed = False
            
            # Draw all annotations with highlights
            try:
                for i in range(len(annotations)):
                    for j in range(len(annotations[i])):
                        annotation = annotations[i][j]
                        
                        # Handle freehand drawing points
                        if isinstance(annotation, tuple) and len(annotation) == 2 and isinstance(annotation[0], (int, float)):
                            if j > 0 and isinstance(annotations[i][j-1], tuple) and len(annotations[i][j-1]) == 2:
                                pt1 = tuple(map(int, annotations[i][j-1]))  # Convert to integers
                                pt2 = tuple(map(int, annotation))  # Convert to integers
                                cv2.line(imgCurrent, pt1, pt2, (0, 0, 200), 2)
                        
                        # Handle shape annotations
                        elif isinstance(annotation, tuple) and len(annotation) == 2 and isinstance(annotation[0], str):
                            shape_type, params = annotation
                            color = HIGHLIGHT_COLOR if (i, j) in highlightedShapes else (0, 0, 200)
                            thickness = HIGHLIGHT_THICKNESS if (i, j) in highlightedShapes else 2
                            
                            if shape_type in ["vertical_line", "horizontal_line", "diagonal_line"]:
                                try:
                                    start_point = tuple(map(int, [float(x) for x in params[0]]))
                                    end_point = tuple(map(int, [float(x) for x in params[1]]))
                                    cv2.line(imgCurrent, start_point, end_point, color, thickness)
                                except ValueError as e:
                                    print(f"Error drawing line: {str(e)}")
                                    continue
                            
                            elif shape_type == "rectangle":
                                try:
                                    points = np.array([[float(x) for x in point] for point in params], dtype=np.int32)
                                    cv2.polylines(imgCurrent, [points.reshape((-1, 1, 2))], True, color, thickness)
                                except ValueError as e:
                                    print(f"Error drawing rectangle: {str(e)}")
                                    continue
                            
                            elif shape_type == "square":
                                try:
                                    x, y, w, h = [float(param) for param in params]
                                    cv2.rectangle(imgCurrent, (int(x), int(y)), (int(x+w), int(y+h)), color, thickness)
                                except ValueError as e:
                                    print(f"Error drawing square: {str(e)}")
                                    continue
                            
                            elif shape_type == "circle":
                                try:
                                    center_x, center_y, radius = [float(param) for param in params]
                                    cv2.circle(imgCurrent, (int(center_x), int(center_y)), int(radius), color, thickness)
                                except ValueError as e:
                                    print(f"Error drawing circle: {str(e)}")
                                    continue
                            
                            elif shape_type == "triangle":
                                try:
                                    points = np.array([[float(x) for x in point] for point in params], dtype=np.int32)
                                    cv2.polylines(imgCurrent, [points.reshape((-1, 1, 2))], True, color, thickness)
                                except ValueError as e:
                                    print(f"Error drawing triangle: {str(e)}")
                                    continue
                                    
            except Exception as e:
                print(f"Error drawing annotations: {str(e)}")
            
            # Adding webcam image on slides
            imgSmall = cv2.resize(img, (ws, hs))
            h, w, _ = imgCurrent.shape
            imgCurrent[0:hs, w - ws:w] = imgSmall
            
            cv2.imshow("Image", img)
            cv2.imshow("Slides", imgCurrent)
            
            key = cv2.waitKey(1)
            if key == ord('q'):
                break
        
        cap.release()
        cv2.destroyAllWindows()
        return redirect('presentation_list')
    except Presentation.DoesNotExist:
        return HttpResponseNotFound("Presentation not found")
