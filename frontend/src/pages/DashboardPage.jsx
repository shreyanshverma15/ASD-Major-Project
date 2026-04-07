import { useEffect, useMemo, useState } from "react";
import api from "../api/axios";
import { useAuth } from "../context/AuthContext";
import Navbar from "../components/Navbar";
import StatCard from "../components/StatCard";
import SectionCard from "../components/SectionCard";
import NotificationBell from "../components/NotificationBell";
import MapView from "../components/MapView";
import ChatBox from "../components/ChatBox";

const storeItems = [
  { name: "Vitamin Tablets", price: 250 },
  { name: "Digital Thermometer", price: 180 },
  { name: "BP Monitor", price: 1450 }
];

function DashboardPage() {
  const { user, logout } = useAuth();
  const [activeTab, setActiveTab] = useState(user.role === "admin" ? "admin" : "overview");
  const [dashboard, setDashboard] = useState({
    users: 0,
    patients: 0,
    appointments: 0,
    orders: 0
  });
  const [users, setUsers] = useState([]);
  const [patients, setPatients] = useState([]);
  const [appointments, setAppointments] = useState([]);
  const [orders, setOrders] = useState([]);
  const [cart, setCart] = useState([]);
  const [notifications, setNotifications] = useState([]);
  const [search, setSearch] = useState("");
  const [statusFilter, setStatusFilter] = useState("");
  const [uploadMessage, setUploadMessage] = useState("");
  const [forms, setForms] = useState({
    patient: { user: "", age: "", gender: "Male", bloodGroup: "", disease: "" },
    appointment: {
      patient: "",
      doctor: "",
      appointmentDate: "",
      appointmentTime: "",
      reason: ""
    }
  });

  const doctors = useMemo(
    () => users.filter((item) => item.role === "doctor"),
    [users]
  );
  const patientsUsers = useMemo(
    () => users.filter((item) => item.role === "patient"),
    [users]
  );

  const loadData = async () => {
    const requests = [
      api.get("/appointments", { params: { search, status: statusFilter } }),
      api.get("/orders", { params: { search } }),
      api.get("/notifications"),
      api.get("/orders/cart")
    ];

    if (user.role === "admin") {
      requests.unshift(
        api.get("/admin/dashboard"),
        api.get("/users", { params: { search } }),
        api.get("/patients", { params: { search } })
      );
    } else {
      requests.unshift(
        Promise.resolve({ data: dashboard }),
        api.get("/users/contacts"),
        api.get("/patients", { params: { search } })
      );
    }

    const [
      dashboardRes,
      usersRes,
      patientsRes,
      appointmentsRes,
      ordersRes,
      notificationsRes,
      cartRes
    ] = await Promise.all(requests);

    setDashboard(dashboardRes.data);
    setUsers(usersRes.data);
    setPatients(patientsRes.data);
    setAppointments(appointmentsRes.data);
    setOrders(ordersRes.data);
    setNotifications(notificationsRes.data);
    setCart(cartRes.data);
  };

  useEffect(() => {
    loadData();
  }, [search, statusFilter]);

  const handleLogout = () => {
    logout();
  };

  const updateForm = (section, key, value) => {
    setForms((prev) => ({
      ...prev,
      [section]: { ...prev[section], [key]: value }
    }));
  };

  // Create patient
  const createPatient = async (e) => {
    e.preventDefault();
    await api.post("/patients", forms.patient);
    setForms((prev) => ({
      ...prev,
      patient: { user: "", age: "", gender: "Male", bloodGroup: "", disease: "" }
    }));
    loadData();
  };

  // Create appointment
  const createAppointment = async (e) => {
    e.preventDefault();
    await api.post("/appointments", forms.appointment);
    setForms((prev) => ({
      ...prev,
      appointment: {
        patient: "",
        doctor: "",
        appointmentDate: "",
        appointmentTime: "",
        reason: ""
      }
    }));
    loadData();
  };

  // Delete patient
  const removePatient = async (id) => {
    await api.delete(`/patients/${id}`);
    loadData();
  };

  // Update patient
  const editPatient = async (item) => {
    const disease = window.prompt("Update disease", item.disease || "");
    const age = window.prompt("Update age", item.age || "");

    if (disease === null || age === null) return;

    await api.put(`/patients/${item._id}`, {
      disease,
      age: Number(age)
    });
    loadData();
  };

  // Update appointment status
  const updateAppointmentStatus = async (id, status) => {
    await api.put(`/appointments/${id}`, { status });
    loadData();
  };

  // Delete appointment
  const removeAppointment = async (id) => {
    await api.delete(`/appointments/${id}`);
    loadData();
  };

  // Add item to cart
  const addItemToCart = async (item) => {
    await api.post("/orders/cart", { ...item, quantity: 1 });
    loadData();
  };

  // Place order
  const placeOrder = async () => {
    await api.post("/orders/place");
    loadData();
  };

  // Update order status
  const updateOrderStatus = async (id, orderStatus) => {
    await api.put(`/orders/${id}`, { orderStatus });
    loadData();
  };

  // Upload file
  const handleUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const formData = new FormData();
    formData.append("file", file);
    const { data } = await api.post("/uploads", formData, {
      headers: { "Content-Type": "multipart/form-data" }
    });
    setUploadMessage(data.filePath);
  };

  // Mark notification read
  const markRead = async (id) => {
    await api.put(`/notifications/${id}/read`);
    loadData();
  };

  const renderOverview = () => (
    <>
      <div className="stats-grid">
        <StatCard label="Users" value={dashboard.users || users.length} />
        <StatCard label="Patients" value={dashboard.patients || patients.length} />
        <StatCard label="Appointments" value={dashboard.appointments || appointments.length} />
        <StatCard label="Orders" value={dashboard.orders || orders.length} />
      </div>

      <SectionCard title="Quick Search & Filters">
        <div className="inline-form">
          <input
            type="text"
            placeholder="Search users, patients, doctors, orders"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
          />
          <select value={statusFilter} onChange={(e) => setStatusFilter(e.target.value)}>
            <option value="">All Appointment Status</option>
            <option value="scheduled">Scheduled</option>
            <option value="completed">Completed</option>
            <option value="cancelled">Cancelled</option>
          </select>
        </div>
      </SectionCard>

      <SectionCard title="Appointments">
        <div className="list-grid">
          {appointments.map((item) => (
            <div key={item._id} className="list-card">
              <p>
                <strong>Patient:</strong> {item.patient?.name}
              </p>
              <p>
                <strong>Doctor:</strong> {item.doctor?.name}
              </p>
              <p>
                <strong>Date:</strong> {item.appointmentDate} {item.appointmentTime}
              </p>
              <p>
                <strong>Reason:</strong> {item.reason}
              </p>
              <p>
                <strong>Status:</strong> {item.status}
              </p>
              {(user.role === "admin" || user.role === "doctor") && (
                <div className="row-gap">
                  <button
                    className="secondary-btn small-btn"
                    onClick={() => updateAppointmentStatus(item._id, "completed")}
                  >
                    Mark Completed
                  </button>
                  <button
                    className="danger-btn small-btn"
                    onClick={() => updateAppointmentStatus(item._id, "cancelled")}
                  >
                    Cancel
                  </button>
                  {user.role === "admin" && (
                    <button
                      className="danger-btn small-btn"
                      onClick={() => removeAppointment(item._id)}
                    >
                      Delete
                    </button>
                  )}
                </div>
              )}
            </div>
          ))}
        </div>
      </SectionCard>
    </>
  );

  const renderOrders = () => (
    <>
      <SectionCard title="Medical Store">
        <div className="list-grid">
          {storeItems.map((item) => (
            <div key={item.name} className="list-card">
              <p>
                <strong>{item.name}</strong>
              </p>
              <p>Price: Rs. {item.price}</p>
              <button className="primary-btn small-btn" onClick={() => addItemToCart(item)}>
                Add to Cart
              </button>
            </div>
          ))}
        </div>
      </SectionCard>

      <SectionCard title="Cart & COD Checkout">
        <div className="list-grid">
          {cart.map((item, index) => (
            <div key={`${item.name}-${index}`} className="list-card">
              <p>{item.name}</p>
              <p>Qty: {item.quantity}</p>
              <p>Total: Rs. {item.price * item.quantity}</p>
            </div>
          ))}
        </div>
        <button className="primary-btn" onClick={placeOrder} disabled={!cart.length}>
          Place Order with COD
        </button>
      </SectionCard>

      <SectionCard title="Orders">
        <div className="list-grid">
          {orders.map((item) => (
            <div key={item._id} className="list-card">
              <p>
                <strong>User:</strong> {item.user?.name}
              </p>
              <p>
                <strong>Total:</strong> Rs. {item.totalAmount}
              </p>
              <p>
                <strong>Payment:</strong> {item.paymentMethod} ({item.paymentStatus})
              </p>
              <p>
                <strong>Status:</strong> {item.orderStatus}
              </p>
              {user.role === "admin" && (
                <button
                  className="secondary-btn small-btn"
                  onClick={() => updateOrderStatus(item._id, "delivered")}
                >
                  Mark Delivered
                </button>
              )}
            </div>
          ))}
        </div>
      </SectionCard>
    </>
  );

  const renderUpload = () => (
    <SectionCard title="File Uploads">
      <input type="file" onChange={handleUpload} />
      {uploadMessage && <p className="info-text">Uploaded file: {uploadMessage}</p>}
      <p className="muted-text">
        This uses local uploads and can be replaced with cloud storage later.
      </p>
    </SectionCard>
  );

  const renderMap = () => (
    <SectionCard title="Hospital Location">
      <MapView />
    </SectionCard>
  );

  const renderNotifications = () => (
    <SectionCard title="Notifications">
      <NotificationBell notifications={notifications} onRead={markRead} />
    </SectionCard>
  );

  const renderAdmin = () => (
    <>
      <SectionCard title="Create Patient">
        <form className="grid-form" onSubmit={createPatient}>
          <select
            value={forms.patient.user}
            onChange={(e) => updateForm("patient", "user", e.target.value)}
            required
          >
            <option value="">Select Patient User</option>
            {patientsUsers.map((item) => (
              <option key={item._id} value={item._id}>
                {item.name}
              </option>
            ))}
          </select>
          <input
            type="number"
            placeholder="Age"
            value={forms.patient.age}
            onChange={(e) => updateForm("patient", "age", e.target.value)}
            required
          />
          <select
            value={forms.patient.gender}
            onChange={(e) => updateForm("patient", "gender", e.target.value)}
          >
            <option value="Male">Male</option>
            <option value="Female">Female</option>
            <option value="Other">Other</option>
          </select>
          <input
            placeholder="Blood Group"
            value={forms.patient.bloodGroup}
            onChange={(e) => updateForm("patient", "bloodGroup", e.target.value)}
          />
          <input
            placeholder="Disease"
            value={forms.patient.disease}
            onChange={(e) => updateForm("patient", "disease", e.target.value)}
          />
          <button className="primary-btn" type="submit">
            Add Patient
          </button>
        </form>
      </SectionCard>

      <SectionCard title="Create Appointment">
        <form className="grid-form" onSubmit={createAppointment}>
          <select
            value={forms.appointment.patient}
            onChange={(e) => updateForm("appointment", "patient", e.target.value)}
            required
          >
            <option value="">Select Patient</option>
            {patientsUsers.map((item) => (
              <option key={item._id} value={item._id}>
                {item.name}
              </option>
            ))}
          </select>
          <select
            value={forms.appointment.doctor}
            onChange={(e) => updateForm("appointment", "doctor", e.target.value)}
            required
          >
            <option value="">Select Doctor</option>
            {doctors.map((item) => (
              <option key={item._id} value={item._id}>
                {item.name}
              </option>
            ))}
          </select>
          <input
            type="date"
            value={forms.appointment.appointmentDate}
            onChange={(e) => updateForm("appointment", "appointmentDate", e.target.value)}
            required
          />
          <input
            placeholder="Time"
            value={forms.appointment.appointmentTime}
            onChange={(e) => updateForm("appointment", "appointmentTime", e.target.value)}
            required
          />
          <input
            placeholder="Reason"
            value={forms.appointment.reason}
            onChange={(e) => updateForm("appointment", "reason", e.target.value)}
            required
          />
          <button className="primary-btn" type="submit">
            Book Appointment
          </button>
        </form>
      </SectionCard>

      <SectionCard title="Users">
        <div className="list-grid">
          {users.map((item) => (
            <div key={item._id} className="list-card">
              <p>
                <strong>{item.name}</strong>
              </p>
              <p>{item.email}</p>
              <p>{item.role}</p>
            </div>
          ))}
        </div>
      </SectionCard>

      <SectionCard title="Patients CRUD">
        <div className="list-grid">
          {patients.map((item) => (
            <div key={item._id} className="list-card">
              <p>
                <strong>{item.user?.name}</strong>
              </p>
              <p>Age: {item.age}</p>
              <p>Disease: {item.disease}</p>
              <button
                className="secondary-btn small-btn"
                onClick={() => editPatient(item)}
              >
                Edit
              </button>
              <button className="danger-btn small-btn" onClick={() => removePatient(item._id)}>
                Delete
              </button>
            </div>
          ))}
        </div>
      </SectionCard>
    </>
  );

  return (
    <div className="dashboard-page">
      <Navbar
        user={user}
        onLogout={handleLogout}
        activeTab={activeTab}
        setActiveTab={setActiveTab}
      />

      <div className="content-wrap">
        {activeTab === "admin" && user.role === "admin" && renderAdmin()}
        {activeTab === "overview" && renderOverview()}
        {activeTab === "appointments" && renderOverview()}
        {activeTab === "orders" && renderOrders()}
        {activeTab === "upload" && renderUpload()}
        {activeTab === "map" && renderMap()}
        {activeTab === "chat" && (
          <SectionCard title="Real-Time Chat">
            <ChatBox user={user} />
          </SectionCard>
        )}
        {activeTab === "notifications" && renderNotifications()}
      </div>
    </div>
  );
}

export default DashboardPage;
