from typing import List, Optional
from pydantic import BaseModel, Field

class ExperienceBullet(BaseModel):
    id: str = Field(..., description="Sequential ID, e.g., exp_1_b1, exp_1_b2")
    text: str = Field(..., description="Exact verbatim or minimally cleaned bullet text")
    metrics: List[str] = Field(default_factory=list, description="Explicit numbers/percentages present in this bullet")

class ExperienceItem(BaseModel):
    id: str = Field(..., description="Sequential ID, e.g., exp_1, exp_2")
    role: str
    company: str
    duration: Optional[str] = None
    bullets: List[ExperienceBullet] = Field(default_factory=list)

class ResumeDoc(BaseModel):
    candidate_name: Optional[str] = None
    summary: Optional[str] = None
    skills: List[str] = Field(default_factory=list)
    experience: List[ExperienceItem] = Field(default_factory=list)
    education: List[str] = Field(default_factory=list)

class RequirementItem(BaseModel):
    id: str = Field(..., description="Sequential ID, e.g., req_1, pref_1")
    text: str = Field(..., description="Requirement or responsibility text")
    category: str = Field(..., description="Either 'required', 'preferred', or 'experience'")

class JobDescriptionDoc(BaseModel):
    title: str
    company: Optional[str] = None
    requirements: List[RequirementItem] = Field(default_factory=list)
    keywords: List[str] = Field(default_factory=list)
