import os

def get_workspace_root() -> str:
    """
    Returns the absolute path to the root directory of this python worker.
    """
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def resolve_path(path: str) -> str:
    """
    Resolves a path to be absolute. If it is relative, it is resolved
    relative to the current working directory (os.getcwd()).
    """
    if not path:
        return ""
    if os.path.isabs(path):
        return os.path.normpath(path)
    return os.path.normpath(os.path.join(os.getcwd(), path))


def validate_file_access(file_path: str, must_exist: bool = True) -> bool:
    """
    Validates that a file path is safe and accessible.
    Optionally checks if the file must exist on disk.
    """
    if not file_path:
        return False
        
    resolved = resolve_path(file_path)
    
    # Check for disallowed dangerous file extensions
    ext = os.path.splitext(resolved)[1].lower()
    dangerous_extensions = {".exe", ".bat", ".cmd", ".ps1", ".vbs", ".scr", ".sh"}
    if ext in dangerous_extensions:
        return False
        
    if must_exist:
        return os.path.isfile(resolved)
        
    # Check if parent directory is writable/creatable
    parent_dir = os.path.dirname(resolved)
    if not parent_dir:
        return True
    return os.path.isdir(parent_dir) or os.path.exists(parent_dir)
