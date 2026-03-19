function toggleMenu() {
    const navLinks = document.getElementById("navLinks");
    if (navLinks) {
        navLinks.classList.toggle("show");
    }
}

function calculateFee() {
    const teamSize = document.getElementById("team_size");
    const feeDisplay = document.getElementById("feeDisplay");
    if (!teamSize || !feeDisplay) return;

    let fee = 600;
    if (teamSize.value === "3") fee = 750;
    if (teamSize.value === "4") fee = 900;

    feeDisplay.innerText = "Expected Fee: ₹" + fee;
}

function toggleMembers() {
    const teamSize = document.getElementById("team_size");
    const member3 = document.getElementById("member3block");
    const member4 = document.getElementById("member4block");

    if (!teamSize) return;

    if (member3) {
        member3.style.display = (teamSize.value === "3" || teamSize.value === "4") ? "block" : "none";
    }

    if (member4) {
        member4.style.display = (teamSize.value === "4") ? "block" : "none";
    }
}

function initRevealAnimation() {
    const elements = document.querySelectorAll(".reveal");
    if (!elements.length) return;

    const observer = new IntersectionObserver((entries) => {
        entries.forEach((entry) => {
            if (entry.isIntersecting) {
                entry.target.classList.add("active");
            }
        });
    }, { threshold: 0.12 });

    elements.forEach((el) => observer.observe(el));
}

function initTiltCards() {
    const cards = document.querySelectorAll(".tilt-card");
    if (!cards.length) return;

    cards.forEach((card) => {
        card.addEventListener("mousemove", (e) => {
            const rect = card.getBoundingClientRect();
            const x = e.clientX - rect.left;
            const y = e.clientY - rect.top;

            const midX = rect.width / 2;
            const midY = rect.height / 2;

            const rotateY = ((x - midX) / midX) * 5;
            const rotateX = -((y - midY) / midY) * 5;

            card.style.transform = `perspective(900px) rotateX(${rotateX}deg) rotateY(${rotateY}deg) translateY(-4px)`;
        });

        card.addEventListener("mouseleave", () => {
            card.style.transform = "perspective(900px) rotateX(0deg) rotateY(0deg) translateY(0px)";
        });
    });
}

document.addEventListener("DOMContentLoaded", () => {
    toggleMembers();
    calculateFee();
    initRevealAnimation();
    initTiltCards();
});
