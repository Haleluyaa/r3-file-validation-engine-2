import subprocess
import sys
import lib.common as common

def main():
    """
        Script work flow:
        1. Load and gen config from config.json
        2. Generate current date and time
        3. Execute robot for each job in config.json
        4. Generate report for each job
    """
    global_config = common.load_config("config/config.json")
    base_path = global_config.get("base_path", "")
    execute_jobs = global_config.get("execute", [])
    jobs_configured = global_config.get("Job_configured", {})

    if not execute_jobs:
        print("No jobs to execute.")
        sys.exit(0)

    for job in execute_jobs:
        print(f"\n======================================")
        print(f"       Running Job: {job}")
        print(f"======================================\n")
    
        job_config = jobs_configured.get(job)
        ### Data type : Dict obj ####
        # print(f"job_config: {job_config}")

        if not job_config:
            print(f"Warning: Configuration for {job} not found. Skipping...")
            continue
    
        # Map from json keys to robot variable names
        var_map = {
            "input_excel": "FILE_NAME",
            "sheet_name": "SHEET_NAME",
            "sheet_format": "SHEET_FORMAT",
            "sheet_field": "SHEET_FIELD",
            "input_file": "REPORT_FILE",
            "output_result": "OUTPUT_EXCEL"
        }

        cmd = [sys.executable, "-m", "robot", "-L", "TRACE", "-d", f"report/{job}"]
    
        for json_key, robot_var in var_map.items():
            if json_key in job_config:
                if json_key == "output_result":
                    if isinstance(job_config[json_key], str) and job_config[json_key] != "":
                        cmd.extend(["-v", f"{robot_var}:{job_config['output_result']}_{common.gen_current_ddmmyyyyhhmmss()}.xlsx"])
                    else:
                        cmd.extend(["-v", f"{robot_var}:{job}_{common.gen_current_ddmmyyyyhhmmss()}.xlsx"])
                else:
                    cmd.extend(["-v", f"{robot_var}:{job_config[json_key]}"])
        cmd.append("testcase/Script.robot")
        subprocess.run(cmd)

if __name__ == "__main__":
    main()