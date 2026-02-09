const slides = document.querySelectorAll('.slide');
const prevBtn = document.getElementById('prevBtn');
const nextBtn = document.getElementById('nextBtn');
const currentIndicator = document.getElementById('current');
const notesBtn = document.getElementById('notesBtn');
const closeNotes = document.getElementById('closeNotes');
const notesDrawer = document.getElementById('notesDrawer');
const notesText = document.getElementById('notesText');
const notesIndex = document.getElementById('notesIndex');

let currentSlideIndex = 0;

function updateSlide() {
    slides.forEach((slide, index) => {
        slide.classList.remove('active', 'prev');
        if (index === currentSlideIndex) {
            slide.classList.add('active');
        } else if (index < currentSlideIndex) {
            slide.classList.add('prev');
        }
    });

    currentIndicator.textContent = currentSlideIndex + 1;
    updateNotes();
}

function updateNotes() {
    const currentSlide = slides[currentSlideIndex];
    const notes = currentSlide.querySelector('.speaker-notes-content').innerHTML;
    notesText.innerHTML = notes;
    notesIndex.textContent = currentSlideIndex + 1;
}

function nextSlide() {
    if (currentSlideIndex < slides.length - 1) {
        currentSlideIndex++;
        updateSlide();
    }
}

function prevSlide() {
    if (currentSlideIndex > 0) {
        currentSlideIndex--;
        updateSlide();
    }
}

// Event Listeners
nextBtn.addEventListener('click', nextSlide);
prevBtn.addEventListener('click', prevSlide);

document.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowRight' || e.key === ' ') nextSlide();
    if (e.key === 'ArrowLeft') prevSlide();
});

notesBtn.addEventListener('click', () => {
    notesDrawer.classList.add('open');
});

closeNotes.addEventListener('click', () => {
    notesDrawer.classList.remove('open');
});

// Initialize
updateSlide();
updateNotes();

// PPTX Export Logic
const downloadBtn = document.getElementById('downloadPptx');

downloadBtn.addEventListener('click', () => {
    let pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';

    // Define Master Slide / Theme
    pptx.defineSlideMaster({
        title: "MASTER_SLIDE",
        background: { color: "0f172a" },
        objects: [
            { rect: { x: 0, y: "90%", w: "100%", h: "10%", fill: { color: "fbbf24" } } },
            { text: { text: "IT CONSULTANT MASTERCLASS - [Nama Anda]", options: { x: 0.5, y: "92%", color: "0f172a", fontSize: 12, bold: true } } }
        ]
    });

    slides.forEach((slide, index) => {
        let pptxSlide = pptx.addSlide({ masterName: "MASTER_SLIDE" });

        // Extract content
        const h1 = slide.querySelector('h1')?.innerText || "";
        const subtitle = slide.querySelector('h2')?.innerText || slide.querySelector('.subtitle')?.innerText || "";

        // Add Title
        pptxSlide.addText(h1, {
            x: 0.5, y: 0.5, w: "90%", h: 1,
            fontSize: 36, color: "fbbf24", fontFace: "Poppins", bold: true
        });

        // Add Subtitle
        if (subtitle) {
            pptxSlide.addText(subtitle, {
                x: 0.5, y: 1.3, w: "90%", h: 0.5,
                fontSize: 18, color: "cbd5e1", fontFace: "Inter"
            });
        }

        // Add content based on slide type (Lists, Cards, etc)
        let yPos = 2.0;

        // Process lists
        const listItems = slide.querySelectorAll('li');
        if (listItems.length > 0) {
            listItems.forEach((li, i) => {
                pptxSlide.addText(li.innerText, {
                    x: 0.8, y: yPos, w: "80%", h: 0.4,
                    fontSize: 14, color: "f8fafc", bullet: true
                });
                yPos += 0.5;
            });
        }

        // Process cards/mini-cards
        const cards = slide.querySelectorAll('.card, .mini-card, .f-card, .challenge, .case-point');
        if (cards.length > 0) {
            cards.forEach((card, i) => {
                pptxSlide.addText(card.innerText, {
                    x: (i % 2 === 0 ? 0.8 : 5.2),
                    y: yPos + (Math.floor(i / 2) * 0.8),
                    w: 4.0, h: 0.6,
                    fill: { color: "1e293b" },
                    color: "f8fafc", fontSize: 12,
                    align: "center", valign: "middle",
                    line: { color: "334155", width: 1 }
                });
            });
        }

        // Add Speaker Notes to PPTX
        const notes = slide.querySelector('.speaker-notes-content')?.innerText || "";
        pptxSlide.addNotes(notes);
    });

    pptx.writeFile({ fileName: "Presentasi_IT_Consultant.pptx" });
});
