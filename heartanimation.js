const path = document.querySelector(".path");
const length = path.getTotalLength();

const scale = 0.3;

for (let i = 0; i < length; i += 0.5) {
    const point = path.getPointAtLength(i);
    const vector = new THREE.Vector3(
        (point.x - 300) * scale,
        -(point.y - 276) * scale,
        0
    );

    // NOTE: += (add) not = (overwrite). This keeps each point on the heart
    // and just nudges it a little, giving the soft / fuzzy sprayed edge.
    vector.x += (Math.random() - 0.5) * 8;
    vector.y += (Math.random() - 0.5) * 8;
    vector.z += (Math.random() - 0.5) * 20;

    VerticalAlignSection.push(vector);

    // Every particle flies out from the centre (0,0,0) and settles onto the
    // heart. A random start time (instead of i * 0.002) makes them converge
    // organically from all over, rather than sweeping left-to-right.
    tl.from(vector, {
        x: 0,
        y: 0,
        z: 0,
        ease: "power2.inOut",
        duration: random(2, 5)
    }, random(0, 2));
}
