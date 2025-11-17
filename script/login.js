document.getElementById("loginForm").addEventListener("submit", async (e) => {
  e.preventDefault();

  const username = document.getElementById("username").value.trim();
  const password = document.getElementById("password").value.trim();
  const errorMsg = document.getElementById("errorMessage");

  try {
    const res = await fetch("https://desktop-backend.onrender.com/api/admin/login", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ username, password }),
    });

    const data = await res.json();

    if (res.ok) {
      // ✅ Save token + admin data + ROLE
      localStorage.setItem("token", data.token);
      localStorage.setItem("admin", JSON.stringify(data.admin));
      localStorage.setItem("userRole", data.admin.role || 'super_admin'); // ✅ ADD THIS LINE

      // Redirect
      window.location.href = "dashboard.html";
    } else {
      errorMsg.innerText = data.message || "Invalid credentials";
      errorMsg.style.display = "block";
    }
  } catch (error) {
    console.error("Login error:", error);
    errorMsg.innerText = "Server error. Please try again later.";
    errorMsg.style.display = "block";
  }
});








