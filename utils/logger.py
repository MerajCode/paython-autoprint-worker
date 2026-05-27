import sys
import json
import logging
from datetime import datetime

class JsonFormatter(logging.Formatter):
    """
    Custom logging formatter that outputs logs as single-line JSON objects,
    ideal for parsing by parent processes like Electron.
    """
    def format(self, record):
        log_data = {
            "timestamp": datetime.fromtimestamp(record.created).isoformat(),
            "level": record.levelname,
            "message": record.getMessage()
        }
        
        # Add custom attributes if available
        if hasattr(record, "queue_id") and record.queue_id:
            log_data["queue_id"] = record.queue_id
        if hasattr(record, "action") and record.action:
            log_data["action"] = record.action
            
        return json.dumps(log_data)


def setup_logger(name="worker", json_mode=False):
    """
    Sets up and configures the logger.
    
    Args:
        name (str): Name of the logger.
        json_mode (bool): If True, logs will be formatted as JSON lines.
        
    Returns:
        logging.Logger: The configured logger instance.
    """
    logger = logging.getLogger(name)
    logger.setLevel(logging.INFO)
    
    # Prevent adding handlers multiple times if logger is already set up
    if logger.handlers:
        # Update formatting for existing handlers if needed
        for handler in logger.handlers:
            if json_mode:
                handler.setFormatter(JsonFormatter())
            else:
                formatter = logging.Formatter(
                    '[%(asctime)s] [%(levelname)s] %(message)s',
                    datefmt='%Y-%m-%d %H:%M:%S'
                )
                handler.setFormatter(formatter)
        return logger

    # Log to stdout (or stderr, but stdout is typically used in the production guide for worker communication)
    handler = logging.StreamHandler(sys.stdout)
    if json_mode:
        handler.setFormatter(JsonFormatter())
    else:
        formatter = logging.Formatter(
            '[%(asctime)s] [%(levelname)s] %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        handler.setFormatter(formatter)
        
    logger.addHandler(handler)
    return logger
