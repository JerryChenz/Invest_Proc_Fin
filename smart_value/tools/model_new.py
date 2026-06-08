import os
import shutil
from smart_value.tools.find_docs import get_template_paths, models_folder


def new_stock_model(ticker: str):
    """
    Creates a new stock model using the latest template.
    Only requires the ticker symbol.
    """
    if not ticker or not isinstance(ticker, str):
        raise ValueError("Valid ticker symbol is required.")

    # Get the latest template
    template_path_list = get_template_paths()
    if not template_path_list:
        raise FileNotFoundError("No template found.")

    template_path = template_path_list[0]  # Latest template
    template_basename = os.path.basename(template_path)

    # Create model filename (e.g., AAPL_Model_vX.xlsx)
    model_basename = template_basename.replace("_Template", "")
    model_name = f"{ticker.upper()}_{model_basename}"

    # Ensure models folder exists
    os.makedirs(models_folder, exist_ok=True)

    model_path = os.path.join(models_folder, model_name)

    if not os.path.exists(model_path):
        shutil.copy(template_path, model_path)
        print(f"New model created: {model_name}")
    else:
        print(f"Model already exists: {model_name}")

    # Optional: Auto-open the model in Excel
    try:
        import xlwings as xw
        with xw.App(visible=True) as app:
            app.books.open(model_path)
    except ImportError:
        print(f"Model saved at: {model_path}")
    except Exception as e:
        print(f"Model created successfully but could not auto-open: {e}")

    return model_path
