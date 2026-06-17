import subprocess
import sys
import os
import lib.common as common
import time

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
        os.environ["CURRENT_JOB"] = job
        print(f"\n======================================")
        print(f"       Running Job: {job}")
        print(f"======================================\n")
    
        job_config = jobs_configured.get(job)
       
        if not job_config:
            print(f"Warning: Configuration for {job} not found. Skipping...")
            continue
        print(f"job_config.eliminator: {job_config.get('eliminator')}")
        if job_config.get("eliminator") is not None:
            print("1")
            pass
        else:
            print("2")
            pass

        # Map from json keys to robot variable names
        var_map = {
            "input_excel": "INPUT_EXCEL",
            "sheet_name": "SHEET_NAME",
            "sheet_format": "SHEET_FORMAT",
            "sheet_field": "SHEET_FIELD",
            "input_file": "INPUT_FILE",
            "output_result": "OUTPUT_EXCEL",
            "eliminator": "ELIMINATOR",
            "is_decoding": "IS_DECODING",
            "encoding": "ENCODING"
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
    start_time = time.time()
    main()
    end_time = time.time()

    elapsed_seconds = end_time - start_time
    elapsed_minutes = elapsed_seconds / 60

    print(f"ใช้เวลา: {elapsed_seconds:.2f} วินาที")
    print(f"ใช้เวลา: {elapsed_minutes:.2f} นาที")


