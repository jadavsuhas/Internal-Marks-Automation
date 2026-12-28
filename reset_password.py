from getpass import getpass
import app

if __name__ == "__main__":
    new_password = getpass("New HOD password (minimum 8 characters): ")
    confirm = getpass("Confirm new HOD password: ")
    if len(new_password) < 8:
        raise SystemExit("Use at least 8 characters.")
    if new_password != confirm:
        raise SystemExit("Passwords did not match.")
    with app.app.app_context():
        if not app.one("select 1 from users where username='hod'"):
            raise SystemExit("HOD account was not found. Start the app once to initialize it.")
        app.run("UPDATE users SET pw=? WHERE username='hod'", app.hpw(new_password))
    print("HOD password updated successfully.")
