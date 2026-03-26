import azure.functions as func
import logging
from auto_monthly_report import monthly_report
app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)

@app.route(route="http_trigger")
def http_trigger(req: func.HttpRequest) -> func.HttpResponse:
    logging.info('Python HTTP trigger function processed a request.')
    
    try:
        name = monthly_report()
        if name:
            return name
    
    except Exception as e:
        logging.error(f"Error in monthly_report: {str(e)}")
        return func.HttpResponse(f"Error generating monthly report: {str(e)}", status_code=500) 
